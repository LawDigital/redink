' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: SharedMethods.MainLLM.vb
' Purpose: Implements the shared LLM invocation pipeline, including prompt
'          preparation, anonymization and re-identification, request templating,
'          OAuth token refresh, HTTP execution, response extraction, and token
'          usage logging.
'
' Architecture:
'  - Post-processing:
'      - `PostCorrection` optionally runs a second-stage corrective LLM pass.
'  - Core pipeline (`LLM`):
'      - Applies cancellation, anonymization, and prompt normalization.
'      - Refreshes OAuth-backed API credentials when configured.
'      - Builds endpoint and request payloads from model templates.
'      - Supports GET/POST execution, dual-call flows, retries, and timeouts.
'      - Normalizes SSE-style payloads and extracts configured response content.
'      - Re-identifies text, cleans output, and appends citations where needed.
'  - Diagnostics and accounting:
'      - Logs token usage, prompts, and optional cost records.
'  - Utility helpers:
'      - JSON extraction, MIME normalization, and token estimation helpers.
'
' Notes:
'  - This file is the central shared LLM runtime used across add-ins and
'    special-service/tooling scenarios.
' Security:
'  - API debug output is sanitized at the disk-writing sink; bearer/access/refresh
'    tokens, API keys, client secrets, passwords and private-key material are redacted.
'
' =============================================================================

' The compiled version of Red Ink also ...
'
' Includes qpdf 12.4.2 in the Word and Excel add-ins, licensed under Apache-2.0 (https://github.com/qpdf/qpdf).
' Includes zlib 1.4 in the Word and Excel PDF worker, licensed under the zlib license (https://github.com/madler/zlib).
' Includes libjpeg-turbo 3.2.1 in the Word and Excel PDF worker under its IJG and BSD-style licenses (https://github.com/libjpeg-turbo/libjpeg-turbo). Both deployments include full copyright, license and runtime notices in Resources/PdfTools/THIRD-PARTY-NOTICES.txt.
Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.IO
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Threading
Imports System.Windows.Forms
Imports Newtonsoft.Json.Linq
Imports SharedLibrary.SharedLibrary.SharedContext

Namespace SharedLibrary

    ''' <summary>
    ''' Represents an LLM transport failure that remained transient (for example
    ''' HTTP 429/503) but could not be recovered within the bounded transport
    ''' retry budget. Tooling hosts use this type to stop cleanly without
    ''' consuming model-turn repair budgets or entering forced-finalization loops.
    ''' </summary>
    Public NotInheritable Class LlmTransientTransportException
        Inherits System.Exception

        Public ReadOnly Property StatusCode As Integer
        Public ReadOnly Property AttemptCount As Integer
        Public ReadOnly Property MaxAttempts As Integer
        Public ReadOnly Property RetryProfile As LlmTransportRetryProfile

        Public Sub New(statusCode As Integer,
                       attemptCount As Integer,
                       maxAttempts As Integer,
                       retryProfile As LlmTransportRetryProfile,
                       message As String)
            MyBase.New(message)
            Me.StatusCode = statusCode
            Me.AttemptCount = attemptCount
            Me.MaxAttempts = maxAttempts
            Me.RetryProfile = retryProfile
        End Sub
    End Class

    Partial Public Class SharedMethods

        ' <summary>
        ' Turns an error originating in a model request into a short user-facing
        ' notice. Raw exceptions remain available to the caller for diagnostics.
        ' Never include endpoints, credentials, response bodies or stack traces.
        ' </summary>
        Public Shared Function FormatModelRequestFailureForUser(requestException As System.Exception) As System.String
            If requestException Is Nothing Then
                Return "Inky could not complete the model request. Please try again."
            End If

            If TypeOf requestException Is System.TimeoutException Then
                Return "Inky did not receive an answer from the AI service in time. Please try again."
            End If

            Dim transient As LlmTransientTransportException = TryCast(requestException, LlmTransientTransportException)
            If transient IsNot Nothing Then
                Return "The AI service is temporarily unavailable (HTTP " &
                    transient.StatusCode.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    "). Please try again shortly."
            End If

            If TypeOf requestException Is System.Net.Http.HttpRequestException OrElse
               TypeOf requestException Is System.Net.WebException Then
                Return "Inky could not reach the AI service or the service rejected the request. Please try again."
            End If

            ' Some model-service failures contain a brief, useful explanation.
            ' Display only plain, bounded descriptions. Never show an endpoint,
            ' response JSON, credential, local path, stack trace or source snippet.
            Dim detail As System.String = If(requestException.Message, System.String.Empty).Trim()
            If detail.Length > 0 AndAlso detail.Length <= 240 AndAlso
               Not System.Text.RegularExpressions.Regex.IsMatch(detail,
                   "(?i)(https?://|bearer|authorization|api[_ -]?key|secret|password|access[_ -]?token|refresh[_ -]?token|stack trace|system[.]|[\r\n{}<>]|[a-z]:[\\]|[/]home[/]|[/]users[/])") Then
                Return "The AI service reported: " & detail
            End If

            Return "The AI service could not complete this request. Please try again. If it happens again, contact support."
        End Function

        Private Shared Function IsTransientTransportStatusCode(statusCode As Integer) As Boolean
            Select Case statusCode
                Case 408, 425, 429, 502, 503, 504
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function ClampTransientRetryDelayMilliseconds(requestedMilliseconds As Long,
                                                                     cumulativeDelayMilliseconds As Integer,
                                                                     retryPolicy As LlmTransportRetryPolicy,
                                                                     isServerDirectedDelay As Boolean) As Integer
            If retryPolicy Is Nothing Then
                Throw New System.ArgumentNullException(NameOf(retryPolicy))
            End If

            Dim remainingBudget As Integer =
                System.Math.Max(0, retryPolicy.MaxCumulativeDelayMilliseconds - cumulativeDelayMilliseconds)

            If retryPolicy.Profile = LlmTransportRetryProfile.Unattended Then
                remainingBudget = System.Math.Min(
                    remainingBudget,
                    LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                        retryPolicy.MaxTransientFailureWallClockMilliseconds))
            End If

            If remainingBudget <= 0 Then Return 0

            Dim bounded As Long = System.Math.Max(0L, requestedMilliseconds)
            Dim perDelayLimit As Integer =
                If(isServerDirectedDelay,
                   retryPolicy.MaxRetryAfterDelayMilliseconds,
                   retryPolicy.MaxFallbackDelayMilliseconds)
            bounded = System.Math.Min(bounded, CLng(perDelayLimit))
            bounded = System.Math.Min(bounded, CLng(remainingBudget))
            Return CInt(bounded)
        End Function

        Private Shared Function GetBoundedTransientRetryDelayMilliseconds(retryAfterMilliseconds As Integer,
                                                                          retryIndex As Integer,
                                                                          cumulativeDelayMilliseconds As Integer,
                                                                          retryPolicy As LlmTransportRetryPolicy) As Integer
            If retryPolicy Is Nothing Then
                Throw New System.ArgumentNullException(NameOf(retryPolicy))
            End If

            Dim hasRetryAfter As Boolean = retryAfterMilliseconds > 0
            Dim requested As Long = retryAfterMilliseconds
            If Not hasRetryAfter Then
                requested = retryPolicy.GetFallbackDelayMilliseconds(retryIndex)
            End If

            Return ClampTransientRetryDelayMilliseconds(
                requested,
                cumulativeDelayMilliseconds,
                retryPolicy,
                isServerDirectedDelay:=hasRetryAfter)
        End Function

        Private Shared Function ClampRawRetryAfterMilliseconds(requestedMilliseconds As Long) As Integer
            If requestedMilliseconds <= 0L Then Return 0
            If requestedMilliseconds >= System.Int32.MaxValue Then Return System.Int32.MaxValue
            Return CInt(requestedMilliseconds)
        End Function

        Private Shared Function GetRetryAfterMilliseconds(headers As System.Net.Http.Headers.HttpResponseHeaders) As Integer
            If headers Is Nothing OrElse headers.RetryAfter Is Nothing Then Return 0

            Try
                If headers.RetryAfter.Delta.HasValue Then
                    Return ClampRawRetryAfterMilliseconds(
                        CLng(System.Math.Ceiling(headers.RetryAfter.Delta.Value.TotalMilliseconds)))
                End If

                If headers.RetryAfter.Date.HasValue Then
                    Dim delta As System.TimeSpan = headers.RetryAfter.Date.Value - System.DateTimeOffset.UtcNow
                    Return ClampRawRetryAfterMilliseconds(
                        CLng(System.Math.Ceiling(System.Math.Max(0.0R, delta.TotalMilliseconds))))
                End If
            Catch
            End Try

            Return 0
        End Function

        Private Shared Function ParseRetryAfterMilliseconds(value As String) As Integer
            Dim raw As String = If(value, "").Trim()
            If raw = "" Then Return 0

            Dim seconds As Integer
            If System.Int32.TryParse(raw, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, seconds) Then
                Return ClampRawRetryAfterMilliseconds(CLng(System.Math.Max(0, seconds)) * 1000L)
            End If

            Dim retryDate As System.DateTimeOffset
            If System.DateTimeOffset.TryParse(raw,
                                              System.Globalization.CultureInfo.InvariantCulture,
                                              System.Globalization.DateTimeStyles.AssumeUniversal Or System.Globalization.DateTimeStyles.AdjustToUniversal,
                                              retryDate) Then
                Dim delta As System.TimeSpan = retryDate - System.DateTimeOffset.UtcNow
                Return ClampRawRetryAfterMilliseconds(
                    CLng(System.Math.Ceiling(System.Math.Max(0.0R, delta.TotalMilliseconds))))
            End If

            Return 0
        End Function

        Private Shared Function BuildTransientTransportExhaustedMessage(statusCode As Integer,
                                                                        attemptCount As Integer,
                                                                        maxAttempts As Integer) As String
            Return $"HTTP Error {statusCode} when accessing the LLM endpoint. The provider remained temporarily unavailable after {attemptCount} bounded attempt(s) (maximum {maxAttempts}); automatic transport retries have stopped."
        End Function

        Private Shared Function ThrowOrReportTransientTransportExhausted(context As ISharedContext,
                                                                          statusCode As Integer,
                                                                          attemptCount As Integer,
                                                                          maxAttempts As Integer,
                                                                          endpoint As String,
                                                                          requestBody As String,
                                                                          hideSplash As Boolean,
                                                                          toolExecution As Boolean,
                                                                          retryProfile As LlmTransportRetryProfile) As String
            Dim errMsg As String = BuildTransientTransportExhaustedMessage(statusCode, attemptCount, maxAttempts)
            System.Diagnostics.Debug.WriteLine(
                "[LLM TRANSIENT TRANSPORT EXHAUSTED] profile=" & retryProfile.ToString() & "; " & errMsg)
            If context IsNot Nothing AndAlso context.INI_APIDebug Then
                WriteDebugError(errMsg, endpoint, requestBody)
            End If

            ' Never surface a transport failure as model content. Hidden/headless and
            ' tooling callers receive a typed exception so orchestration can distinguish
            ' infrastructure failure from an assistant response. Visible interactive
            ' callers retain the historic dialog + empty-result behavior.
            If toolExecution OrElse hideSplash OrElse retryProfile = LlmTransportRetryProfile.Unattended Then
                Throw New LlmTransientTransportException(
                    statusCode, attemptCount, maxAttempts, retryProfile, errMsg)
            End If

            ShowCustomMessageBox(errMsg)
            Return ""
        End Function

        ''' <summary>
        ''' Applies the Swiss orthography display preference only to ordinary presentation prose.
        ''' Markdig owns Markdown structure recognition; only proven LiteralInline source spans are
        ''' rewritten, while structural/literal regions stay byte-for-byte unchanged.
        ''' </summary>
        Private Shared Function ApplyDoubleSForPresentation(value As System.String) As System.String
            If System.String.IsNullOrEmpty(value) OrElse value.IndexOf(System.Convert.ToChar(223)) < 0 Then
                Return value
            End If

            ' A structured top-level result is data rather than presentation prose.
            Try
                Dim token As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JToken.Parse(value)
                If token IsNot Nothing AndAlso
                   (token.Type = Newtonsoft.Json.Linq.JTokenType.Object OrElse
                    token.Type = Newtonsoft.Json.Linq.JTokenType.Array) Then

                    Return value
                End If
            Catch ex As System.Exception
                ' Plain assistant text is expected to fail JSON parsing.
            End Try

            Dim document As Markdig.Syntax.MarkdownDocument
            Try
                Dim pipeline As Markdig.MarkdownPipeline =
                    CreateMarkdownHtmlPipeline(
                        useSoftlineBreakAsHardlineBreak:=False,
                        usePreciseSourceLocation:=True)

                document = Markdig.Markdown.Parse(value, pipeline)
            Catch ex As System.Exception
                ' A display preference must never corrupt output if Markdown parsing itself fails.
                System.Diagnostics.Debug.WriteLine(
                    "[DOUBLE-S PRESENTATION] Markdig parse failed; preserving original text. " & ex.Message)
                Return value
            End Try

            Dim taskStatusProtectedStart As System.Int32 =
                GetDoubleSTaskStatusProtectedStart(value)

            Dim protectedInlineSourceSpans As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan) =
                CollectDoubleSProtectedInlineSourceSpans(value)

            Dim proseSpans As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan) =
                CollectDoubleSProseSourceSpans(
                    document,
                    value,
                    taskStatusProtectedStart)

            If proseSpans.Count = 0 Then
                Return value
            End If

            Dim output As New System.Text.StringBuilder(value.Length + 16)
            Dim sourceIndex As System.Int32 = 0

            For Each proseSpan As Markdig.Syntax.SourceSpan In proseSpans
                Dim spanStart As System.Int32 = proseSpan.Start
                Dim spanEnd As System.Int32 = proseSpan.End

                If taskStatusProtectedStart >= 0 Then
                    If spanStart >= taskStatusProtectedStart Then
                        Exit For
                    End If
                    If spanEnd >= taskStatusProtectedStart Then
                        spanEnd = taskStatusProtectedStart - 1
                    End If
                End If

                If spanEnd < spanStart OrElse spanStart < sourceIndex Then
                    Continue For
                End If

                If spanStart > sourceIndex Then
                    output.Append(value.Substring(sourceIndex, spanStart - sourceIndex))
                End If

                AppendDoubleSProseSourceRange(
                    output,
                    value,
                    spanStart,
                    spanEnd,
                    protectedInlineSourceSpans)
                sourceIndex = spanEnd + 1
            Next

            If sourceIndex < value.Length Then
                output.Append(value.Substring(sourceIndex))
            End If

            Return output.ToString()
        End Function

        Private Shared Function CollectDoubleSProseSourceSpans(
            document As Markdig.Syntax.MarkdownDocument,
            source As System.String,
            taskStatusProtectedStart As System.Int32
        ) As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)

            Dim result As New System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)()
            Dim protectedBlockSpans As New System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)()
            Dim protectedReferenceLabelSpans As New System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)()

            For Each markdownObject As Markdig.Syntax.MarkdownObject In
                Markdig.Syntax.MarkdownObjectExtensions.Descendants(document)

                If TypeOf markdownObject Is Markdig.Syntax.QuoteBlock Then
                    Dim quoteBlock As Markdig.Syntax.QuoteBlock =
                        DirectCast(markdownObject, Markdig.Syntax.QuoteBlock)
                    If IsDoubleSUsableSourceSpan(quoteBlock.Span, source.Length) Then
                        protectedBlockSpans.Add(quoteBlock.Span)
                    End If
                    Continue For
                End If

                If TypeOf markdownObject Is Markdig.Syntax.Inlines.LinkInline Then
                    Dim link As Markdig.Syntax.Inlines.LinkInline =
                        DirectCast(markdownObject, Markdig.Syntax.Inlines.LinkInline)

                    ' In shortcut/collapsed reference links the visible first label is also the
                    ' structural reference identifier. Protect the whole link source span so a
                    ' presentation rewrite cannot change link resolution. Full reference links
                    ' keep a separate second label and may still rewrite visible link prose.
                    If IsDoubleSSharedReferenceLabel(link, source) AndAlso
                       IsDoubleSUsableSourceSpan(link.Span, source.Length) Then
                        protectedReferenceLabelSpans.Add(link.Span)
                    End If
                End If
            Next

            Dim htmlLiteralDepth As System.Int32 = 0

            For Each markdownObject As Markdig.Syntax.MarkdownObject In
                Markdig.Syntax.MarkdownObjectExtensions.Descendants(document)

                If TypeOf markdownObject Is Markdig.Syntax.Inlines.HtmlInline Then
                    Dim htmlInline As Markdig.Syntax.Inlines.HtmlInline =
                        DirectCast(markdownObject, Markdig.Syntax.Inlines.HtmlInline)

                    Dim depthDelta As System.Int32 =
                        GetDoubleSLiteralHtmlTagDepthDelta(htmlInline.Tag)

                    If depthDelta < 0 Then
                        htmlLiteralDepth = System.Math.Max(0, htmlLiteralDepth + depthDelta)
                    ElseIf depthDelta > 0 Then
                        htmlLiteralDepth += depthDelta
                    End If

                    Continue For
                End If

                If htmlLiteralDepth <> 0 OrElse
                   Not TypeOf markdownObject Is Markdig.Syntax.Inlines.LiteralInline Then
                    Continue For
                End If

                Dim literal As Markdig.Syntax.Inlines.LiteralInline =
                    DirectCast(markdownObject, Markdig.Syntax.Inlines.LiteralInline)

                If Not IsDoubleSUsableSourceSpan(literal.Span, source.Length) Then
                    Continue For
                End If

                If taskStatusProtectedStart >= 0 AndAlso literal.Span.Start >= taskStatusProtectedStart Then
                    Continue For
                End If

                If DoubleSSpanOverlapsAny(literal.Span, protectedBlockSpans) OrElse
                   DoubleSSpanOverlapsAny(literal.Span, protectedReferenceLabelSpans) Then
                    Continue For
                End If

                result.Add(literal.Span)
            Next

            result.Sort(
                Function(left As Markdig.Syntax.SourceSpan, right As Markdig.Syntax.SourceSpan) As System.Int32
                    Return left.Start.CompareTo(right.Start)
                End Function)

            Return result
        End Function

        Private Shared Function IsDoubleSSharedReferenceLabel(
            link As Markdig.Syntax.Inlines.LinkInline,
            source As System.String
        ) As System.Boolean

            If link Is Nothing OrElse link.Reference Is Nothing Then
                Return False
            End If

            If link.IsShortcut Then
                Return True
            End If

            If Not IsDoubleSUsableSourceSpan(link.Span, source.Length) Then
                Return True
            End If

            Dim sourceLength As System.Int32 = link.Span.End - link.Span.Start + 1
            If sourceLength < 2 Then
                Return True
            End If

            Dim linkSource As System.String = source.Substring(link.Span.Start, sourceLength)
            Return linkSource.EndsWith("[]", System.StringComparison.Ordinal)
        End Function

        Private Shared Function DoubleSSpanOverlapsAny(
            span As Markdig.Syntax.SourceSpan,
            protectedSpans As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)
        ) As System.Boolean

            For Each protectedSpan As Markdig.Syntax.SourceSpan In protectedSpans
                If span.Start <= protectedSpan.End AndAlso span.End >= protectedSpan.Start Then
                    Return True
                End If
            Next

            Return False
        End Function

        Private Shared Function CollectDoubleSProtectedInlineSourceSpans(
            source As System.String
        ) As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)

            Dim result As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan) =
                CollectDoubleSQuotedSourceSpans(source)

            Dim index As System.Int32 = 0
            While index < source.Length
                If IsLiteralReferenceStart(source, index) Then
                    Dim literalEnd As System.Int32 = index + 1
                    While literalEnd < source.Length AndAlso
                          Not System.Char.IsWhiteSpace(source(literalEnd))
                        literalEnd += 1
                    End While

                    result.Add(New Markdig.Syntax.SourceSpan(index, literalEnd - 1))
                    index = literalEnd
                    Continue While
                End If

                index += 1
            End While

            Return result
        End Function

        Private Shared Function CollectDoubleSQuotedSourceSpans(
            source As System.String
        ) As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)

            Dim result As New System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)()
            Dim lineStart As System.Int32 = 0

            While lineStart < source.Length
                Dim lineEnd As System.Int32 = lineStart
                While lineEnd < source.Length AndAlso
                      source(lineEnd) <> Microsoft.VisualBasic.ControlChars.Cr AndAlso
                      source(lineEnd) <> Microsoft.VisualBasic.ControlChars.Lf
                    lineEnd += 1
                End While

                Dim index As System.Int32 = lineStart
                While index < lineEnd
                    Dim current As System.Char = source(index)
                    Dim lowDoubleQuote As System.Char = System.Convert.ToChar(&H201E)
                    Dim leftDoubleQuote As System.Char = System.Convert.ToChar(&H201C)
                    Dim rightDoubleQuote As System.Char = System.Convert.ToChar(&H201D)

                    If current = """"c OrElse current = lowDoubleQuote OrElse current = leftDoubleQuote Then
                        Dim closingQuote As System.Char = current
                        If current = lowDoubleQuote Then closingQuote = leftDoubleQuote
                        If current = leftDoubleQuote Then closingQuote = rightDoubleQuote

                        Dim closingIndex As System.Int32 = index + 1
                        While closingIndex < lineEnd
                            If source(closingIndex) = closingQuote AndAlso
                               Not IsBackslashEscaped(source, closingIndex) Then
                                Exit While
                            End If
                            closingIndex += 1
                        End While

                        If closingIndex >= lineEnd Then
                            If lineEnd > index Then
                                result.Add(New Markdig.Syntax.SourceSpan(index, lineEnd - 1))
                            End If
                            Exit While
                        End If

                        result.Add(New Markdig.Syntax.SourceSpan(index, closingIndex))
                        index = closingIndex + 1
                        Continue While
                    End If

                    index += 1
                End While

                If lineEnd >= source.Length Then
                    Exit While
                End If

                If source(lineEnd) = Microsoft.VisualBasic.ControlChars.Cr AndAlso
                   lineEnd + 1 < source.Length AndAlso
                   source(lineEnd + 1) = Microsoft.VisualBasic.ControlChars.Lf Then
                    lineStart = lineEnd + 2
                Else
                    lineStart = lineEnd + 1
                End If
            End While

            Return result
        End Function

        Private Shared Function GetDoubleSProtectedSourceEnd(
            index As System.Int32,
            rangeEnd As System.Int32,
            protectedSpans As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan)
        ) As System.Int32

            Dim protectedEnd As System.Int32 = -1

            For Each protectedSpan As Markdig.Syntax.SourceSpan In protectedSpans
                If index >= protectedSpan.Start AndAlso index <= protectedSpan.End Then
                    protectedEnd = System.Math.Max(protectedEnd, protectedSpan.End)
                End If
            Next

            If protectedEnd < index Then
                Return -1
            End If

            Return System.Math.Min(protectedEnd, rangeEnd)
        End Function

        Private Shared Function GetDoubleSTaskStatusProtectedStart(value As System.String) As System.Int32
            Dim location As Global.SharedLibrary.Agents.TaskStatusFooterParser.TaskStatusEnvelopeLocation =
                Global.SharedLibrary.Agents.TaskStatusFooterParser.LocateTrailingEnvelope(value)

            If location Is Nothing OrElse Not location.IsPresent Then
                Return -1
            End If

            Dim protectedStart As System.Int32 = location.StartIndex
            Dim remainingPrecedingEnvelopes As System.Int32 = location.FooterCount - 1

            While remainingPrecedingEnvelopes > 0 AndAlso protectedStart > 0
                Dim prefix As System.String = value.Substring(0, protectedStart).TrimEnd()
                Dim preceding As Global.SharedLibrary.Agents.TaskStatusFooterParser.TaskStatusEnvelopeLocation =
                    Global.SharedLibrary.Agents.TaskStatusFooterParser.LocateTrailingEnvelope(prefix)

                If preceding Is Nothing OrElse Not preceding.IsPresent Then
                    Exit While
                End If

                protectedStart = preceding.StartIndex
                remainingPrecedingEnvelopes -= 1
            End While

            Return protectedStart
        End Function

        Private Shared Function GetDoubleSLiteralHtmlTagDepthDelta(tag As System.String) As System.Int32
            If System.String.IsNullOrWhiteSpace(tag) Then
                Return 0
            End If

            Dim trimmed As System.String = tag.Trim()
            If trimmed.Length < 3 OrElse trimmed(0) <> "<"c Then
                Return 0
            End If

            Dim nameStart As System.Int32 = 1
            Dim isClosing As System.Boolean = False

            If nameStart < trimmed.Length AndAlso trimmed(nameStart) = "/"c Then
                isClosing = True
                nameStart += 1
            End If

            Dim nameEnd As System.Int32 = nameStart
            While nameEnd < trimmed.Length AndAlso System.Char.IsLetter(trimmed(nameEnd))
                nameEnd += 1
            End While

            If nameEnd = nameStart Then
                Return 0
            End If

            Dim tagName As System.String = trimmed.Substring(nameStart, nameEnd - nameStart)
            If Not System.String.Equals(tagName, "code", System.StringComparison.OrdinalIgnoreCase) AndAlso
               Not System.String.Equals(tagName, "pre", System.StringComparison.OrdinalIgnoreCase) Then
                Return 0
            End If

            If nameEnd < trimmed.Length AndAlso
               Not System.Char.IsWhiteSpace(trimmed(nameEnd)) AndAlso
               trimmed(nameEnd) <> ">"c AndAlso
               trimmed(nameEnd) <> "/"c Then
                Return 0
            End If

            If isClosing Then
                Return -1
            End If

            If trimmed.EndsWith("/>", System.StringComparison.Ordinal) Then
                Return 0
            End If

            Return 1
        End Function

        Private Shared Function IsDoubleSUsableSourceSpan(
            span As Markdig.Syntax.SourceSpan,
            sourceLength As System.Int32
        ) As System.Boolean

            Return span.Start >= 0 AndAlso
                   span.End >= span.Start AndAlso
                   span.End < sourceLength
        End Function

        Private Shared Sub AppendDoubleSProseSourceRange(
            output As System.Text.StringBuilder,
            source As System.String,
            startIndex As System.Int32,
            endIndex As System.Int32,
            protectedInlineSourceSpans As System.Collections.Generic.List(Of Markdig.Syntax.SourceSpan))

            Dim index As System.Int32 = startIndex

            While index <= endIndex
                Dim protectedEnd As System.Int32 =
                    GetDoubleSProtectedSourceEnd(index, endIndex, protectedInlineSourceSpans)

                If protectedEnd >= index Then
                    output.Append(source.Substring(index, protectedEnd - index + 1))
                    index = protectedEnd + 1
                    Continue While
                End If

                Dim current As System.Char = source(index)
                If current = System.Convert.ToChar(223) Then
                    output.Append("ss")
                Else
                    output.Append(current)
                End If

                index += 1
            End While
        End Sub

        Private Shared Function IsBackslashEscaped(value As System.String, index As System.Int32) As System.Boolean
            Dim slashCount As System.Int32 = 0
            Dim probe As System.Int32 = index - 1
            While probe >= 0 AndAlso value(probe) = "\"c
                slashCount += 1
                probe -= 1
            End While
            Return (slashCount Mod 2) = 1
        End Function

        Private Shared Function IsLiteralReferenceStart(value As System.String, index As System.Int32) As System.Boolean
            If System.String.IsNullOrEmpty(value) OrElse index < 0 OrElse index >= value.Length Then Return False

            If value.IndexOf("https://", index, System.StringComparison.OrdinalIgnoreCase) = index OrElse
               value.IndexOf("http://", index, System.StringComparison.OrdinalIgnoreCase) = index OrElse
               value.IndexOf("file://", index, System.StringComparison.OrdinalIgnoreCase) = index OrElse
               value.IndexOf("mailto:", index, System.StringComparison.OrdinalIgnoreCase) = index Then
                Return True
            End If

            If index + 2 < value.Length AndAlso
               System.Char.IsLetter(value(index)) AndAlso
               value(index + 1) = ":"c AndAlso
               (value(index + 2) = "\"c OrElse value(index + 2) = "/"c) Then
                Return True
            End If

            Return index + 1 < value.Length AndAlso value(index) = "\"c AndAlso value(index + 1) = "\"c
        End Function

        ''' <summary>
        ''' Optionally performs a post-processing LLM call as configured by <paramref name="context"/> and returns the resulting text.
        ''' </summary>
        ''' <param name="context">Shared configuration context used to read post-correction settings and model/API selection.</param>
        ''' <param name="inputText">Input text to be passed through the post-correction prompt.</param>
        ''' <param name="UseSecondAPI">If <c>True</c>, uses the secondary API/model configuration from <paramref name="context"/>.</param>
        ''' <returns>The original <paramref name="inputText"/> if post-correction is not configured; otherwise the post-corrected text.</returns>
        Public Shared Async Function PostCorrection(context As ISharedContext, inputText As String, Optional ByVal UseSecondAPI As Boolean = False) As Task(Of String)
            Dim OutputText As String = inputText
            If Not String.IsNullOrEmpty(context.INI_PostCorrection) Then

                ' Wait not to overload the API
                Await System.Threading.Tasks.Task.Delay(500)

                OutputText = Await LLM(context, context.INI_PostCorrection, "<TEXTTOPROCESS>" & inputText & "</TEXTTOPROCESS>", "", "", 0, UseSecondAPI)
            End If
            Return OutputText
        End Function



        ''' <summary>
        ''' Calls a configured LLM endpoint and returns extracted response text based on the configured response template/key.
        ''' </summary>
        ''' <param name="context">Shared configuration context used for endpoint templates, headers, model selection, and feature flags.</param>
        ''' <param name="promptSystem">System prompt content used to build the request (may be templated into endpoint/body).</param>
        ''' <param name="promptUser">User prompt content used to build the request (may be templated into endpoint/body).</param>
        ''' <param name="Model">Optional model override; "Default" or empty defers to configured model.</param>
        ''' <param name="Temperature">Optional temperature override; "Default" or empty defers to configured temperature.</param>
        ''' <param name="Timeout">Optional timeout override in milliseconds; 0 defers to configured timeout.</param>
        ''' <param name="UseSecondAPI">If <c>True</c>, uses the secondary API/model configuration from <paramref name="context"/>.</param>
        ''' <param name="Hidesplash">If <c>True</c>, suppresses the countdown splash UI.</param>
        ''' <param name="AddUserPrompt">Optional additional user instruction used for placeholder replacement and logging.</param>
        ''' <param name="FileObject">Optional file/clipboard object reference used for object upload features.</param>
        ''' <param name="cancellationToken">Cancellation token propagated to network calls and linked to splash cancellation.</param>
        ''' <param name="ToolExecution">If <c>True</c> then LLM expects to be in the tooling execution mode when calling an LLM (necessary for building APICall).</c>.</param>
        ''' <param name="transportRetryProfile">Provider-agnostic transport retry profile. Inherit uses the current async-flow scope and otherwise falls back to Interactive.</param>
        ''' <returns>Extracted text from the JSON response. Caller cancellation is propagated; request timeout is surfaced as System.TimeoutException.</returns>
        Public Shared Function LLM(context As ISharedContext, ByVal promptSystem As String, ByVal promptUser As String, Optional ByVal Model As String = "", Optional ByVal Temperature As String = "", Optional ByVal Timeout As Long = 0, Optional ByVal UseSecondAPI As Boolean = False, Optional ByVal Hidesplash As Boolean = False, Optional ByVal AddUserPrompt As String = "", Optional FileObject As String = "", Optional cancellationToken As System.Threading.CancellationToken = Nothing, Optional ToolExecution As Boolean = False, Optional binaryOutputDirectory As String = Nothing, Optional transportRetryProfile As LlmTransportRetryProfile = LlmTransportRetryProfile.Inherit) As System.Threading.Tasks.Task(Of String)
            Return LlmWithFileMimeAsync(context, promptSystem, promptUser, Model, Temperature, Timeout, UseSecondAPI, Hidesplash,
                                        AddUserPrompt, FileObject, cancellationToken, ToolExecution, binaryOutputDirectory, transportRetryProfile)
        End Function

        ' Callers that can recover from an oversized request require a complete prompt or a failure.
        Public Shared Function RequestCompleteTextAsync(context As ISharedContext, promptSystem As System.String,
                promptUser As System.String, secondary As System.Boolean, instruction As System.String) As System.Threading.Tasks.Task(Of System.String)
            Return LlmWithFileMimeAsync(context, promptSystem, promptUser, UseSecondAPI:=secondary, Hidesplash:=True,
                                        AddUserPrompt:=instruction, propagateFailure:=True, rejectPromptTruncation:=True)
        End Function

        Private Shared ReadOnly reviewEndpoints As New System.Collections.Concurrent.ConcurrentDictionary(Of System.String, System.Threading.SemaphoreSlim)(System.StringComparer.OrdinalIgnoreCase)

        ' Structured callers use an isolated context and handle transport failures separately from model content.
        Friend Shared Function RequestReviewTextAsync(context As ISharedContext, promptSystem As System.String, promptUser As System.String,
                timeout As System.Int64, secondary As System.Boolean, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.String)
            Return LlmWithFileMimeAsync(context, promptSystem, promptUser, Timeout:=timeout, UseSecondAPI:=secondary, Hidesplash:=True, cancellationToken:=cancellation, propagateFailure:=True)
        End Function

        Private Shared Async Function LlmWithFileMimeAsync(context As ISharedContext, ByVal promptSystem As String, ByVal promptUser As String, Optional ByVal Model As String = "", Optional ByVal Temperature As String = "", Optional ByVal Timeout As Long = 0, Optional ByVal UseSecondAPI As Boolean = False, Optional ByVal Hidesplash As Boolean = False, Optional ByVal AddUserPrompt As String = "", Optional FileObject As String = "", Optional cancellationToken As System.Threading.CancellationToken = Nothing, Optional ToolExecution As Boolean = False, Optional binaryOutputDirectory As String = Nothing, Optional transportRetryProfile As LlmTransportRetryProfile = LlmTransportRetryProfile.Inherit, Optional fileObjectMimeType As System.String = Nothing, Optional propagateFailure As System.Boolean = False, Optional rejectPromptTruncation As System.Boolean = False) As System.Threading.Tasks.Task(Of String)
            cancellationToken.ThrowIfCancellationRequested()

            Dim transportRetryPolicy As LlmTransportRetryPolicy =
                LlmTransportRetryPolicy.ForProfile(transportRetryProfile)

            Dim isolatedGate As System.Threading.SemaphoreSlim = Nothing
            If propagateFailure AndAlso TypeOf context Is IsolatedModelCallContext AndAlso Not context.INI_APIDebug Then
                Dim configuredModel = If(UseSecondAPI, context.INI_Model_2, context.INI_Model)
                Dim anon = If(UseSecondAPI, context.INI_Anon_2, context.INI_Anon)
                Dim template = If(UseSecondAPI, context.INI_APICall_2, context.INI_APICall)
                Dim endpoint As System.Uri = Nothing
                ' Interactive parameters, anonymization maps and diagnostic files use shared state.
                If System.String.IsNullOrWhiteSpace(anon) AndAlso System.String.IsNullOrWhiteSpace(LoadAnonSettingsForModel(configuredModel)) AndAlso
                    Not System.Text.RegularExpressions.Regex.IsMatch(If(configuredModel, "") & If(template, ""), "\{\s*parameter", System.Text.RegularExpressions.RegexOptions.IgnoreCase) AndAlso
                    System.Uri.TryCreate(If(UseSecondAPI, context.INI_Endpoint_2, context.INI_Endpoint), System.UriKind.Absolute, endpoint) Then
                    isolatedGate = reviewEndpoints.GetOrAdd(endpoint.Authority, Function(key) New System.Threading.SemaphoreSlim(4, 4))
                End If
            End If
            If isolatedGate Is Nothing Then
                Await Agents.AgentGate.EnterAsync(cancellationToken).ConfigureAwait(False)
            Else
                Await isolatedGate.WaitAsync(cancellationToken).ConfigureAwait(False)
            End If
            Dim backgroundScope As HeadlessExecutionScope = Nothing
            Dim requestProfileScope As System.IDisposable = Nothing
            Dim requestFailureScope As System.IDisposable = Nothing
            Try
                If transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended Then
                    ' One logical request owns its bounded retry budget. Do not reset a
                    ' mutable parent budget: other concurrent requests may still use it.
                    backgroundScope = BeginHeadlessExecution()
                    Hidesplash = True
                    requestProfileScope = LlmTransportRetryPolicyScope.Push(transportRetryPolicy.Profile)
                    requestFailureScope = LlmTransportRetryPolicyScope.PushIsolatedFailureBudget()
                End If

                ' Anonymization features

                Dim ModelName As String = If(UseSecondAPI, context.INI_Model_2, context.INI_Model)
                Dim AnonSetting As String = If(UseSecondAPI, context.INI_Anon_2, context.INI_Anon)
                Dim OverrideAnonSetting As String = LoadAnonSettingsForModel(ModelName)
                Dim AnonActive As Boolean = False
                If Not String.IsNullOrWhiteSpace(OverrideAnonSetting) Then AnonSetting = OverrideAnonSetting
                If Not String.IsNullOrWhiteSpace(AnonSetting) Then
                    Dim AnonType As Integer = GetTypeFromSettings(AnonSetting)
                    If AnonType > 0 And Not String.IsNullOrWhiteSpace(promptUser) Then
                        Dim AnonMode As String = GetModeFromSettings(AnonSetting)

                        Dim TTPPrefix As Boolean = False
                        Dim TTPSuffix As Boolean = False
                        If promptUser.TrimStart().StartsWith("<TEXTTOPROCESS>", StringComparison.OrdinalIgnoreCase) Then
                            TTPPrefix = True
                            promptUser = promptUser.TrimStart()
                            promptUser = promptUser.Substring("<TEXTTOPROCESS>".Length)
                        End If
                        If promptUser.TrimEnd().EndsWith("</TEXTTOPROCESS>", StringComparison.OrdinalIgnoreCase) Then
                            TTPSuffix = True
                            promptUser = promptUser.TrimEnd()
                            promptUser = promptUser.Substring(0, promptUser.Length - "</TEXTTOPROCESS>".Length)
                        End If

                        promptUser = AnonymizeText(promptUser, ModelName, AnonMode, AnonType)

                        If String.IsNullOrWhiteSpace(promptUser) Then Return ""

                        If TTPPrefix Then promptUser = "<TEXTTOPROCESS>" & promptUser
                        If TTPSuffix Then promptUser = promptUser & "</TEXTTOPROCESS>"

                        AnonActive = True
                    End If
                End If

                cancellationToken.ThrowIfCancellationRequested()

                Dim splash As Global.SharedLibrary.SharedLibrary.SplashScreenCountDown = Nothing
                Dim splashCancelHandler As System.EventHandler = Nothing
                Dim splashCancelRequested As System.Int32 = 0
                Dim cts As System.Threading.CancellationTokenSource = Nothing

                Dim TokenCountString As String = ""

                Try

                    ' Configure TLS — only allow TLS 1.2 and above.
                    System.Net.ServicePointManager.SecurityProtocol = System.Net.SecurityProtocolType.Tls12
                    System.Net.ServicePointManager.DefaultConnectionLimit = 100

                    ' Initialize API variables
                    Dim Endpoint As String
                    Dim HeaderA As String
                    Dim HeaderB As String
                    Dim APICall As String
                    Dim TemperatureValue As String
                    Dim ModelValue As String
                    Dim TimeoutValue As Long
                    Dim ResponseKey As String
                    Dim NoThink As Boolean

                    ''' <summary>
                    ''' Per-request unique session identifier used for endpoint/body placeholder replacement.
                    ''' </summary>
                    Dim OwnSessionID As String = GenerateUniqueId()

                    ' === Support for two calls in a single run ===
                    Dim sep As String = "¦" ' Unicode broken bar; rarely occurs in URLs/JSON.
                    Dim sep2 As String = ";" ' Separator for multiple parameters in the POST response key list.
                    Dim postEndpoint As String
                    Dim getEndpointTemplate As String = ""
                    Dim postAPICall As String
                    Dim getAPICallTemplate As String = ""
                    Dim postResponseKey As String
                    Dim getResponseKey As String = ""

                    Dim multiCall As Boolean = False

                    If UseSecondAPI Then

                        If context.INI_OAuth2_2 Then
                            context.DecodedAPI_2 = Await GetFreshAccessToken(context, context.INI_OAuth2ClientMail_2, context.INI_OAuth2Scopes_2, context.INI_APIKey_2, context.INI_OAuth2Endpoint_2, context.INI_OAuth2ATExpiry_2, True, Hidesplash, cancellationToken:=cancellationToken)
                            If context.DecodedAPI_2 = "" Then Exit Function
                        End If

                    Else
                        If context.INI_OAuth2 Then
                            context.DecodedAPI = Await GetFreshAccessToken(context, context.INI_OAuth2ClientMail, context.INI_OAuth2Scopes, context.INI_APIKey, context.INI_OAuth2Endpoint, context.INI_OAuth2ATExpiry, False, Hidesplash, cancellationToken:=cancellationToken)
                            If context.DecodedAPI = "" Then Exit Function
                        End If
                    End If

                    If UseSecondAPI Then

                        Dim ModelPlaceholder As String = context.INI_Model_2

                        If Not SharedMethods.ProcessParameterPlaceholders(ModelPlaceholder) Then
                            If Not Hidesplash Then ShowCustomMessageBox("Aborted by user.") Else Return "Aborted by user."
                            Return ""
                        End If

                        Endpoint = Replace(Replace(Replace(context.INI_Endpoint_2, "{model}", ModelPlaceholder), "{apikey}", context.DecodedAPI_2), "{ownsessionid}", OwnSessionID)
                        HeaderA = Replace(Replace(context.INI_HeaderA_2, "{model}", ModelPlaceholder), "{apikey}", context.DecodedAPI_2)
                        HeaderB = Replace(Replace(context.INI_HeaderB_2, "{model}", ModelPlaceholder), "{apikey}", context.DecodedAPI_2)
                        APICall = context.INI_APICall_2
                        ResponseKey = context.INI_Response_2

                        TemperatureValue = If(String.IsNullOrEmpty(Temperature) OrElse Temperature = "Default", context.INI_Temperature_2, Temperature)
                        ModelValue = If(String.IsNullOrEmpty(Model) OrElse Model = "Default", ModelPlaceholder, Model)
                        TimeoutValue = If(Timeout = 0, context.INI_Timeout_2, Timeout)
                        TokenCountString = context.INI_TokenCount_2
                    Else

                        Dim ModelPlaceholder As String = context.INI_Model

                        If Not SharedMethods.ProcessParameterPlaceholders(ModelPlaceholder) Then
                            If Not Hidesplash Then ShowCustomMessageBox("Aborted by user.") Else Return "Aborted by user."
                            Return ""
                        End If

                        Endpoint = Replace(Replace(Replace(context.INI_Endpoint, "{model}", ModelPlaceholder), "{apikey}", context.DecodedAPI), "{ownsessionid}", OwnSessionID)
                        HeaderA = Replace(Replace(context.INI_HeaderA, "{model}", ModelPlaceholder), "{apikey}", context.DecodedAPI)
                        HeaderB = Replace(Replace(context.INI_HeaderB, "{model}", ModelPlaceholder), "{apikey}", context.DecodedAPI)
                        APICall = context.INI_APICall
                        ResponseKey = context.INI_Response

                        TemperatureValue = If(String.IsNullOrEmpty(Temperature) OrElse Temperature = "Default", context.INI_Temperature, Temperature)
                        ModelValue = If(String.IsNullOrEmpty(Model) OrElse Model = "Default", ModelPlaceholder, Model)
                        TimeoutValue = If(Timeout = 0, context.INI_Timeout, Timeout)
                        TokenCountString = context.INI_TokenCount

                        ' Tooling not supported for primary model by definition
                        ToolExecution = False

                    End If

                    If TimeoutValue = 0 Then TimeoutValue = 30000

                    Dim timeoutSeconds As Integer = Math.Max(1, CInt(Math.Ceiling(TimeoutValue / 1000.0)))

                    If Not SharedMethods.ProcessParameterPlaceholders(APICall) Then
                        If Not Hidesplash Then ShowCustomMessageBox("Aborted by user.") Else Return "Aborted by user."
                        Return ""
                    End If

                    NoThink = False
                    If Not String.IsNullOrEmpty(ResponseKey) Then
                        Dim trigger As String = If(TryCast(NoThinkTrigger, String), String.Empty)
                        If Not String.IsNullOrEmpty(trigger) Then

                            Dim idx As Integer = ResponseKey.LastIndexOf(trigger, StringComparison.OrdinalIgnoreCase)
                            If idx >= 0 Then
                                NoThink = True
                                ' Remove ALL occurrences (case-insensitive) and trim.
                                ResponseKey = Regex.Replace(ResponseKey,
                                                            Regex.Escape(trigger),
                                                            String.Empty,
                                                            RegexOptions.IgnoreCase).Trim()
                            End If

                        End If
                    End If

                    ' --- ToolCallMatching trigger inside ResponseKey ---
                    ' Expected form: "(toolcall:<pattern>)" but we remove it even if malformed (e.g. missing ")", missing "<>").
                    ' Define the markers: ToolCallMatchingStart = "(toolcall:", ToolCallMatchingEnd = ")", ToolCallMatchingMiddle = ":"

                    Dim DetectToolCall As String = String.Empty

                    If Not String.IsNullOrEmpty(ResponseKey) Then

                        Dim startMarker As String = ToolCallMatchingStart
                        Dim startIdx As Integer = ResponseKey.IndexOf(startMarker, StringComparison.OrdinalIgnoreCase)

                        If startIdx >= 0 Then
                            ' Find the closing ")" after the marker; if missing, treat as malformed and consume to end.
                            Dim endIdx As Integer = ResponseKey.IndexOf(ToolCallMatchingEnd, startIdx, StringComparison.OrdinalIgnoreCase)
                            Dim triggerLen As Integer = If(endIdx >= 0,
                                   (endIdx - startIdx + ToolCallMatchingEnd.Length),
                                   (ResponseKey.Length - startIdx))

                            Dim triggerText As String = ResponseKey.Substring(startIdx, triggerLen)

                            ' 1) Extract pattern (prefer <...> if present)
                            Dim lt As Integer = triggerText.IndexOf("<"c)
                            Dim gt As Integer = triggerText.LastIndexOf(">"c)

                            If lt >= 0 AndAlso gt > lt Then
                                DetectToolCall = triggerText.Substring(lt + 1, gt - lt - 1).Trim()
                            Else
                                ' 2) Fallback: pattern starts after ":" and ends before ")" (or end of triggerText)
                                Dim colonIdx As Integer = triggerText.IndexOf(ToolCallMatchingMiddle, StringComparison.OrdinalIgnoreCase)
                                If colonIdx >= 0 Then
                                    Dim raw As String = triggerText.Substring(colonIdx + ToolCallMatchingMiddle.Length)
                                    Dim paren As Integer = raw.LastIndexOf(ToolCallMatchingEnd, StringComparison.OrdinalIgnoreCase)
                                    If paren >= 0 Then raw = raw.Substring(0, paren)
                                    DetectToolCall = raw.Trim()
                                End If
                            End If

                            ' Validate .NET regex; if invalid, wipe it (but still remove trigger from ResponseKey)
                            If Not String.IsNullOrWhiteSpace(DetectToolCall) Then
                                Try
                                    Dim rx As New Regex(DetectToolCall)
                                Catch ex As ArgumentException
                                    DetectToolCall = String.Empty
                                End Try
                            End If

                            ' Remove the trigger block from ResponseKey (even if malformed)
                            ResponseKey = (ResponseKey.Substring(0, startIdx) &
                                           ResponseKey.Substring(startIdx + triggerLen)).Trim()
                        End If

                    End If

                    ' Determine RKMode (default = 2) based on trigger markers optionally embedded in ResponseKey.
                    ' (rkmode_all)      -> 1
                    ' (rkmode_longest)  -> 2
                    ' (rkmode_first)    -> 3

                    ' If multiple markers somehow appear, the first one found in the list below (priority order) wins.
                    Dim RKMode As Integer = 2 ' default
                    If Not String.IsNullOrEmpty(ResponseKey) Then
                        Dim modeTriggers = {
                            New With {.Trigger = RKModeTrigger1, .Mode = 1},
                            New With {.Trigger = RKModeTrigger2, .Mode = 2},
                            New With {.Trigger = RKModeTrigger3, .Mode = 3}
                        }

                        For Each mt In modeTriggers
                            Dim idx As Integer = ResponseKey.LastIndexOf(mt.Trigger, StringComparison.OrdinalIgnoreCase)
                            If idx >= 0 Then
                                RKMode = mt.Mode
                                ' Remove the trigger occurrence
                                ResponseKey = (ResponseKey.Substring(0, idx) &
                                               ResponseKey.Substring(idx + mt.Trigger.Length)).Trim()
                                Exit For
                            End If
                        Next
                    End If

                    ' Hidden requests create no splash/controller or WinForms resources.
                    If Not Hidesplash Then
                        splash = New Global.SharedLibrary.SharedLibrary.SplashScreenCountDown("Waiting for the AI to respond...", 0, 0, 0)
                        splashCancelHandler =
                            Sub(sender As System.Object, e As System.EventArgs)
                                ' Record ESC before the controller cancels its own token.
                                ' Never capture/cancel a request CTS from a late UI callback.
                                System.Threading.Interlocked.Exchange(splashCancelRequested, 1)
                            End Sub
                        AddHandler splash.CancelRequested, splashCancelHandler
                    End If

                    ' Cancellation and per-attempt timeout remain active for EVERY request.
                    ' Linking tokens replaces the unsafe UI callback into a disposed CTS.
                    cts = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(
                        cancellationToken,
                        If(splash IsNot Nothing, splash.RequestCancellationToken, System.Threading.CancellationToken.None))
                    Dim ct As System.Threading.CancellationToken = cts.Token

                    Dim lastAttemptTimeoutMilliseconds As System.Int32 = 0
                    Dim restartCountdownAndTimeout As Action(Of String) =
                            Sub(newBaseText As String)
                                Dim effectiveTimeoutMilliseconds As System.Int32 =
                                    System.Convert.ToInt32(
                                        System.Math.Min(
                                            TimeoutValue,
                                            System.Convert.ToInt64(System.Int32.MaxValue)))

                                If transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended Then
                                    Dim remainingFailureBudgetMilliseconds As System.Int32 =
                                        LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                                            transportRetryPolicy.MaxTransientFailureWallClockMilliseconds)

                                    effectiveTimeoutMilliseconds =
                                        System.Math.Max(
                                            1,
                                            System.Math.Min(
                                                effectiveTimeoutMilliseconds,
                                                remainingFailureBudgetMilliseconds))
                                End If

                                lastAttemptTimeoutMilliseconds = effectiveTimeoutMilliseconds
                                cts.CancelAfter(System.TimeSpan.FromMilliseconds(effectiveTimeoutMilliseconds))

                                If Not Hidesplash Then
                                    Dim effectiveTimeoutSeconds As System.Int32 =
                                        System.Math.Max(
                                            1,
                                            CInt(System.Math.Ceiling(effectiveTimeoutMilliseconds / 1000.0R)))
                                    If newBaseText Is Nothing Then
                                        splash.RestartCountdown(effectiveTimeoutSeconds)
                                    Else
                                        splash.RestartCountdown(effectiveTimeoutSeconds, newBaseText)
                                    End If
                                End If
                            End Sub

                    Dim prepareForTransientRetryDelay As Action(Of Integer) =
                            Sub(delayMilliseconds As Integer)
                                ' A retry delay is not a network request timeout. Disable the local
                                ' per-attempt timer while backing off; caller cancellation remains
                                ' active through the linked token. The request timer is restarted
                                ' immediately before the next transport attempt.
                                cts.CancelAfter(System.Threading.Timeout.Infinite)

                                If Not Hidesplash Then
                                    Dim delaySeconds As Integer =
                                        System.Math.Max(1, CInt(System.Math.Ceiling(System.Math.Max(0, delayMilliseconds) / 1000.0R)))
                                    splash.RestartCountdown(delaySeconds, "Slowing down due to AI...")
                                End If
                            End Sub

                    If splash IsNot Nothing Then
                        ' Preserve the incoming context for existing clipboard/UI preparation.
                        Await splash.ShowAsync(ct)
                    End If
                    ct.ThrowIfCancellationRequested()

                    restartCountdownAndTimeout(Nothing)

                    ValidateIsolatedEndpointPromptBudget(context, Endpoint, promptSystem, promptUser)
                    ' Check the final size after any anonymization and before legacy URL substitution.
                    If rejectPromptTruncation AndAlso
                        ((Endpoint.Contains("{promptuser}") AndAlso If(promptUser, "").Length > 32000) OrElse
                         (Endpoint.Contains("{promptsystem}") AndAlso If(promptSystem, "").Length > 32000)) Then
                        Throw New System.IO.InvalidDataException("The complete prompt exceeds the endpoint's 32000-character URL limit.")
                    End If
                    Endpoint = Endpoint.Replace("{promptsystem}", CleanString(Left(promptSystem, 32000)))
                    Endpoint = Endpoint.Replace("{promptuser}", CleanString(Left(promptUser, 32000).Replace("<TEXTTOPROCESS>", "").Replace("</TEXTTOPROCESS>", "").Trim()))
                    Endpoint = Endpoint.Replace("{userinstruction}", CleanString(AddUserPrompt))
                    Endpoint = Endpoint.Trim().Replace(" ", "+")

                    Dim epParts() As String = Endpoint.Split(New String() {sep}, StringSplitOptions.None)
                    Dim apiParts() As String = APICall.Split(New String() {sep}, StringSplitOptions.None)
                    Dim respParts() As String = ResponseKey.Split(New String() {sep}, StringSplitOptions.None)

                    If epParts.Length = 2 AndAlso apiParts.Length = 2 AndAlso respParts.Length = 2 Then
                        postEndpoint = epParts(0)
                        getEndpointTemplate = epParts(1)
                        postAPICall = apiParts(0)
                        getAPICallTemplate = apiParts(1)
                        postResponseKey = respParts(0)
                        getResponseKey = respParts(1)
                        multiCall = True
                    Else
                        postEndpoint = Endpoint
                        postAPICall = APICall
                        postResponseKey = ResponseKey
                    End If

                    Endpoint = postEndpoint
                    APICall = postAPICall
                    ResponseKey = postResponseKey

                    Dim useGetMethod As Boolean = False
                    If Endpoint.StartsWith("get:", System.StringComparison.OrdinalIgnoreCase) Then
                        useGetMethod = True
                        ' Remove "get:" prefix.
                        Endpoint = Endpoint.Substring(4)
                    End If

                    If context.INI_APIDebug Then
                        Dim dbg As New StringBuilder()
                        dbg.AppendLine("[LLM Debug] Pre-request state")
                        dbg.AppendLine($"  Endpoint        = {Endpoint}")
                        dbg.AppendLine($"  HeaderA         = {HeaderA}")
                        dbg.AppendLine($"  HeaderB         = {HeaderB}")
                        dbg.AppendLine($"  DecodedAPI      = {If(UseSecondAPI, context.DecodedAPI_2, context.DecodedAPI)}")
                        dbg.AppendLine($"  DecodedAPI len  = {If(UseSecondAPI, context.DecodedAPI_2, context.DecodedAPI).Length}")
                        dbg.AppendLine($"  useGetMethod    = {useGetMethod}")
                        WriteDebugError(dbg.ToString())
                    End If

                    ' Replace placeholders in the request body
                    Dim requestBody As String = APICall
                    requestBody = requestBody.Replace("{model}", ModelValue)
                    requestBody = requestBody.Replace("{ownsessionid}", OwnSessionID)
                    requestBody = requestBody.Replace("{promptsystem}", CleanString(promptSystem))
                    requestBody = requestBody.Replace("{promptuser}", CleanString(promptUser))
                    requestBody = requestBody.Replace("{userinstruction}", CleanString(AddUserPrompt))
                    requestBody = requestBody.Replace("{temperature}", TemperatureValue)

                    ' Handle Tooling instructions if applicable

                    If ToolExecution Then
                        requestBody = requestBody.Replace(LLM_APICall_Placeholder_ToolDefinitions, context.INI_APICall_ToolInstructions_2)
                        requestBody = requestBody.Replace(LLM_APICall_Placeholder_ToolResponses, context.INI_APICall_ToolResponses_2)
                    Else
                        ' Remove tool placeholders 
                        requestBody = requestBody.Replace(LLM_APICall_Placeholder_ToolDefinitions, "")
                        requestBody = requestBody.Replace(LLM_APICall_Placeholder_ToolResponses, "")
                    End If

                    ' Handle object upload if configured

                    Dim ObjectCall As String = If(UseSecondAPI, context.INI_APICall_Object_2, context.INI_APICall_Object)
                    Dim requiresMultipart As Boolean = ObjectCall.ToLowerInvariant().Trim().StartsWith("multipart:")

                    Dim fileName As String = ""
                    Dim fileBytes() As Byte = Nothing
                    Dim mimeType As String = ""
                    Dim multipart As New System.Net.Http.MultipartFormDataContent()
                    Dim fileFieldName As String = "file" ' Default if not specified

                    If Not String.IsNullOrWhiteSpace(ObjectCall) AndAlso Not String.IsNullOrWhiteSpace(FileObject) Then

                        Try
                            Dim encodedData As String = ""

                            If FileObject.Equals("clipboard", StringComparison.OrdinalIgnoreCase) Then
                                Dim mime As String = Nothing, data As String = Nothing
                                If Not TryGetClipboardObject(mime, data) Then
                                    If Not Hidesplash Then ShowCustomMessageBox("No supported data found in the clipboard.") Else Return "No supported data found in the clipboard."
                                    Return ""
                                End If
                                mimeType = FixMimeType(mime)
                                If Not requiresMultipart Then
                                    encodedData = data
                                Else
                                    fileBytes = System.Convert.FromBase64String(data)
                                    fileName = "clipboard.png"
                                End If
                            Else
                                ' Standard case: file processed via MimeHelper.
                                Dim mresult = MimeHelper.GetFileMimeTypeAndBase64(FileObject)
                                mimeType = FixMimeType(If(fileObjectMimeType, mresult.MimeType).Trim())
                                If Not requiresMultipart Then
                                    encodedData = mresult.EncodedData.Trim()
                                Else
                                    fileBytes = System.IO.File.ReadAllBytes(FileObject)
                                    fileName = System.IO.Path.GetFileName(FileObject)
                                End If
                            End If

                            Dim selectedObjectCall As System.String = ResolveBinaryObjectCall(ObjectCall, mimeType)

                            ' If no matching entry found, show error
                            If selectedObjectCall Is Nothing Then
                                Dim errorMsg As String = $"Error: The file/object provided is of an unsupported MIME type ({mimeType}). None of the configured variants accept this type."
                                If Hidesplash Then
                                    Return errorMsg
                                Else
                                    ShowCustomMessageBox(errorMsg)
                                    Return ""
                                End If
                            End If

                            ' Use the selected entry as the effective ObjectCall
                            ObjectCall = selectedObjectCall
                            requiresMultipart = ObjectCall.ToLowerInvariant().Trim().StartsWith("multipart:")

                            requestBody = requestBody.Replace(LLM_APICall_Placeholder_Objectcall, ObjectCall)

                            If Not requiresMultipart Then
                                requestBody = requestBody.Replace("{mimetype}", mimeType)
                                requestBody = requestBody.Replace("{encodeddata}", encodedData)
                            Else
                                ' Prepare variables

                                Dim config As String

                                ' Remove "multipart:" prefix.
                                config = ObjectCall.Substring("multipart:".Length)

                                ' Split on unescaped semicolons (support ;; as escape for ;).
                                Dim parts As New List(Of String)()
                                Dim current As String = ""
                                Dim i As Integer = 0
                                While i < config.Length
                                    If config(i) = ";"c Then
                                        If i + 1 < config.Length AndAlso config(i + 1) = ";"c Then
                                            current &= ";"c  ' Escaped semicolon
                                            i += 1
                                        Else
                                            parts.Add(current)
                                            current = ""
                                        End If
                                    Else
                                        current &= config(i)
                                    End If
                                    i += 1
                                End While
                                If current.Length > 0 Then parts.Add(current)

                                ' Parse fields and add to multipart.
                                For Each part In parts
                                    Dim idx As Integer = part.IndexOf(":")
                                    If idx > 0 Then
                                        Dim fieldName As String = part.Substring(0, idx).Trim()
                                        Dim fieldValue As String = part.Substring(idx + 1).Trim()
                                        If fieldName.Equals("filefield", StringComparison.OrdinalIgnoreCase) Then
                                            fileFieldName = fieldValue
                                        Else
                                            ' Replace placeholders as needed.
                                            fieldValue = fieldValue.Replace("{model}", ModelValue) _
                                                                   .Replace("{promptsystem}", CleanString(promptSystem)) _
                                                                   .Replace("{promptuser}", CleanString(promptUser)) _
                                                                   .Replace("{temperature}", TemperatureValue) _
                                                                   .Replace("{ownsessionid}", OwnSessionID) _
                                                                   .Replace("{userinstruction}", CleanString(AddUserPrompt))

                                            multipart.Add(New System.Net.Http.StringContent(fieldValue, System.Text.Encoding.UTF8), fieldName)
                                        End If
                                    End If
                                Next
                            End If

                        Catch ex As System.Exception
                    If propagateFailure Then Throw
                            If Not Hidesplash Then ShowCustomMessageBox($"Error encoding '{FileObject}': {ex.Message}") Else Return $"Error encoding '{FileObject}': {ex.Message}"
                            Return ""
                        End Try

                    End If

                    requestBody = requestBody.Replace("{objectcall}", "")
                    ValidateIsolatedSerializedRequestBudget(context, Endpoint, requestBody)

                    Dim Returnvalue As String = ""

                    ' === Multipart uploads: use HttpClient (WebRequest does not support multipart natively) ===
                    If requiresMultipart Then

                        Try
                            Using handler As New System.Net.Http.HttpClientHandler()
                                handler.AutomaticDecompression = System.Net.DecompressionMethods.GZip Or System.Net.DecompressionMethods.Deflate

                                Using client As New System.Net.Http.HttpClient(handler)
                                    client.Timeout = TimeSpan.FromMilliseconds(TimeoutValue)

                                    Try
                                        Dim maxRetries As Integer = transportRetryPolicy.MaxRetries
                                        Dim responseText As String = ""
                                        Dim lastContentType As String = Nothing
                                        Dim pendingRetryDelayMs As Integer = 0
                                        Dim cumulativeRetryDelayMs As Integer = 0
                                        Dim lastTransientStatusCode As System.Int32 = 0

                                        For attempt As Integer = 0 To maxRetries
                                            If attempt > 0 Then
                                                prepareForTransientRetryDelay(pendingRetryDelayMs)
                                                If pendingRetryDelayMs > 0 Then
                                                    Await System.Threading.Tasks.Task.Delay(pendingRetryDelayMs, ct)
                                                    cumulativeRetryDelayMs += pendingRetryDelayMs
                                                End If

                                                If transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended AndAlso
                                                   LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                                                       transportRetryPolicy.MaxTransientFailureWallClockMilliseconds) <= 0 Then
                                                    Return ThrowOrReportTransientTransportExhausted(
                                                        context,
                                                        lastTransientStatusCode,
                                                        attempt,
                                                        maxRetries + 1,
                                                        Endpoint,
                                                        requestBody,
                                                        Hidesplash,
                                                        ToolExecution,
                                                        transportRetryPolicy.Profile)
                                                End If
                                            End If

                                            ' Recreate MultipartFormDataContent on each attempt to avoid duplicate parts.
                                            Dim attemptMultipart As New System.Net.Http.MultipartFormDataContent()

                                            ' Re-add cached string fields (parsed earlier outside the loop).
                                            For Each part In multipart
                                                If TypeOf part Is System.Net.Http.StringContent Then
                                                    Dim name As String = part.Headers.ContentDisposition?.Name?.Trim(""""c)
                                                    If Not String.IsNullOrEmpty(name) Then
                                                        Dim val As String = Await part.ReadAsStringAsync()
                                                        attemptMultipart.Add(New System.Net.Http.StringContent(val, System.Text.Encoding.UTF8), name)
                                                    End If
                                                End If
                                            Next

                                            ' Add file content.
                                            Dim fileContent As New System.Net.Http.ByteArrayContent(fileBytes)
                                            fileContent.Headers.ContentType = New System.Net.Http.Headers.MediaTypeHeaderValue(mimeType)
                                            attemptMultipart.Add(fileContent, fileFieldName, fileName)

                                            Dim postReq As New System.Net.Http.HttpRequestMessage(System.Net.Http.HttpMethod.Post, Endpoint)
                                            postReq.Content = attemptMultipart
                                            ApplyHeaders(postReq.Headers, HeaderA, HeaderB)

                                            restartCountdownAndTimeout(Nothing)

                                            If context.INI_APIDebug Then
                                                Dim multipartInfo As New System.Text.StringBuilder()
                                                multipartInfo.AppendLine($"SENT TO API ({Endpoint}) as multipart:")
                                                For Each content As System.Net.Http.HttpContent In attemptMultipart
                                                    Dim contentName As String = ""
                                                    If content.Headers.ContentDisposition IsNot Nothing Then
                                                        contentName = content.Headers.ContentDisposition.Name
                                                        If Not String.IsNullOrEmpty(contentName) Then
                                                            contentName = contentName.Trim(""""c)
                                                        End If
                                                    End If
                                                    If TypeOf content Is System.Net.Http.StringContent Then
                                                        Dim val As String = Await content.ReadAsStringAsync()
                                                        multipartInfo.AppendLine($" - {contentName}: '{val}'")
                                                    ElseIf TypeOf content Is System.Net.Http.ByteArrayContent Then
                                                        Dim fileNamex As String = ""
                                                        If content.Headers.ContentDisposition IsNot Nothing Then
                                                            fileNamex = content.Headers.ContentDisposition.FileName?.Trim(""""c)
                                                        End If
                                                        multipartInfo.AppendLine($" - {contentName}: <file: '{fileNamex}', type: {content.Headers.ContentType}>")
                                                    Else
                                                        multipartInfo.AppendLine($" - {contentName}: <unknown part type>")
                                                    End If
                                                Next
                                                Debug.WriteLine(multipartInfo.ToString())
                                                Try
                                                    Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                                                    System.IO.File.WriteAllText(System.IO.Path.Combine(desktopPath, "RI_Debug_Sent.json"), multipartInfo.ToString())
                                                Catch
                                                End Try
                                            End If

                                            Dim response = Await client.SendAsync(postReq, System.Net.Http.HttpCompletionOption.ResponseContentRead, ct).ConfigureAwait(False)

                                            lastContentType = If(response.Content IsNot Nothing AndAlso response.Content.Headers IsNot Nothing AndAlso response.Content.Headers.ContentType IsNot Nothing,
                                                     response.Content.Headers.ContentType.ToString(), Nothing)

                                            If response.IsSuccessStatusCode Then
                                                responseText = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)
                                                Exit For
                                            ElseIf IsTransientTransportStatusCode(CInt(response.StatusCode)) Then
                                                lastTransientStatusCode = CInt(response.StatusCode)
                                                LlmTransportRetryPolicyScope.NoteTransientFailure(
                                                    transportRetryPolicy.MaxTransientFailureWallClockMilliseconds)
                                                LlmTransportRetryPolicyScope.ReportTransientAttempt(transportRetryPolicy.Profile, CInt(response.StatusCode), attempt + 1, maxRetries + 1, -1)

                                                If attempt = maxRetries OrElse
                                                   (transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended AndAlso
                                                    LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                                                        transportRetryPolicy.MaxTransientFailureWallClockMilliseconds) <= 0) Then
                                                    Return ThrowOrReportTransientTransportExhausted(
                                                        context,
                                                        CInt(response.StatusCode),
                                                        attempt + 1,
                                                        maxRetries + 1,
                                                        Endpoint,
                                                        requestBody,
                                                        Hidesplash,
                                                        ToolExecution,
                                                        transportRetryPolicy.Profile)
                                                End If

                                                Dim retryAfterMs As Integer = GetRetryAfterMilliseconds(response.Headers)
                                                pendingRetryDelayMs = GetBoundedTransientRetryDelayMilliseconds(
                                                    retryAfterMs,
                                                    attempt,
                                                    cumulativeRetryDelayMs,
                                                    transportRetryPolicy)
                                                LlmTransportRetryPolicyScope.ReportTransientAttempt(transportRetryPolicy.Profile, CInt(response.StatusCode), attempt + 1, maxRetries + 1, pendingRetryDelayMs)
                                                Continue For
                                            Else
                                                Dim errorContent As String = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)
                                                If propagateFailure Then Throw New System.IO.IOException("The model endpoint returned HTTP " & CInt(response.StatusCode).ToString() & ". Check the model connection and service limits.")
                                                Dim errMsg As String = $"HTTP Error {response.StatusCode} when accessing the LLM endpoint: {errorContent}"
                                                If context.INI_APIDebug Then WriteDebugError(errMsg, Endpoint, requestBody, errorContent)
                                                If Not Hidesplash Then ShowCustomMessageBox(errMsg)
                                                Return ""
                                            End If
                                        Next

                                        If context.INI_APIDebug Then
                                            Debug.WriteLine($"RECEIVED FROM API:{Environment.NewLine}{responseText}")
                                            Try
                                                Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                                                System.IO.File.WriteAllText(System.IO.Path.Combine(desktopPath, "RI_Debug_Received.json"), responseText)
                                            Catch
                                            End Try
                                        End If

                                        If String.IsNullOrWhiteSpace(responseText) Then
                                            If context.INI_APIDebug Then WriteDebugError("Empty response from the endpoint.", Endpoint, requestBody)
                                            If Not Hidesplash Then ShowCustomMessageBox("Empty response from the endpoint.")
                                            Return ""
                                        End If

                                        Dim root As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JToken.Parse(responseText)
                                        LogTokenSpending(root, TokenCountString, AddUserPrompt)

                                        ' Safely bypass HandleObject for float array extraction if ResponseKey dictates
                                        If Not String.IsNullOrEmpty(ResponseKey) AndAlso ResponseKey.StartsWith("array:", StringComparison.OrdinalIgnoreCase) Then
                                            ' Strip "array:" prefix (e.g., leaving "data.0.embedding" or "predictions[0].embeddings.values")
                                            Dim arrayPath As String = ResponseKey.Substring(6).Trim()

                                            ' Replace dot notation integers with bracket notation to help SelectToken
                                            arrayPath = System.Text.RegularExpressions.Regex.Replace(arrayPath, "\.(\d+)", "[$1]")

                                            Dim arrayToken As Newtonsoft.Json.Linq.JToken = root.SelectToken(arrayPath)
                                            If arrayToken IsNot Nothing AndAlso arrayToken.Type = Newtonsoft.Json.Linq.JTokenType.Array Then
                                                ' Convert the float array to a pipe-separated string (immune to culture commas)
                                                Dim floats As New List(Of String)()
                                                For Each t In arrayToken
                                                    floats.Add(t.Value(Of Single)().ToString(System.Globalization.CultureInfo.InvariantCulture))
                                                Next
                                                Dim resultString As String = String.Join("|", floats)
                                                If context.INI_APIDebug Then
                                                    System.Diagnostics.Debug.WriteLine($"[Array Extractor] Target Path: '{arrayPath}'")
                                                    System.Diagnostics.Debug.WriteLine($"[Array Extractor] Extracted {floats.Count} float nodes.")
                                                    System.Diagnostics.Debug.WriteLine($"[Array Extractor] Value Preview: {If(resultString.Length > 100, resultString.Substring(0, 100) & "...", resultString)}")
                                                End If
                                                Return resultString
                                            Else
                                                If context.INI_APIDebug Then WriteDebugError("Expected JSON array at path: " & arrayPath, Endpoint, requestBody, responseText)
                                                Return ""
                                            End If
                                        End If


                                        Select Case root.Type
                                            Case Newtonsoft.Json.Linq.JTokenType.Object
                                                Returnvalue = HandleObject(CType(root, Newtonsoft.Json.Linq.JObject), ResponseKey, responseText, RKMode, DetectToolCall, binaryOutputDirectory, Hidesplash, propagateFailure)
                                            Case Newtonsoft.Json.Linq.JTokenType.Array
                                                Dim hasLoop = Regex.IsMatch(ResponseKey, "\{\%\s*for\s+", RegexOptions.Singleline)
                                                If hasLoop Then
                                                    Returnvalue = JsonTemplateFormatter.FormatJsonWithTemplate(responseText, ResponseKey)
                                                Else
                                                    For Each item As Newtonsoft.Json.Linq.JToken In CType(root, Newtonsoft.Json.Linq.JArray)
                                                        If item.Type = Newtonsoft.Json.Linq.JTokenType.Object Then
                                                            Returnvalue &= HandleObject(CType(item, Newtonsoft.Json.Linq.JObject), ResponseKey, responseText, RKMode, DetectToolCall, binaryOutputDirectory, Hidesplash, propagateFailure)
                                                        End If
                                                    Next
                                                End If
                                            Case Else
                                                Dim errMsg As String = $"Unexpected JSON root type: {root.Type} ({responseText})"
                                                If context.INI_APIDebug Then WriteDebugError(errMsg, Endpoint, requestBody, responseText)
                                                If Not Hidesplash Then ShowCustomMessageBox(errMsg)
                                        End Select

                                    Catch ex As System.Net.Http.HttpRequestException When Not ct.IsCancellationRequested
                                        If propagateFailure Then Throw
                                        If context.INI_APIDebug Then WriteDebugError("HTTP request exception (multipart).", Endpoint, requestBody, "", ex)
                                        If Not Hidesplash Then ShowCustomMessageBox($"An HTTP request exception occurred: {ex.Message} when accessing the LLM endpoint.")
                                    Catch ex As TaskCanceledException When ct.IsCancellationRequested
                                        Throw New OperationCanceledException(ct)
                                    Catch ex As TaskCanceledException When Not ct.IsCancellationRequested
                                        If propagateFailure Then Throw New System.TimeoutException("The model request timed out.", ex)
                                        If context.INI_APIDebug Then WriteDebugError("Request to the endpoint timed out.", Endpoint, requestBody, "", ex)
                                        If splash IsNot Nothing Then splash.Close()
                                        If Not Hidesplash Then ShowCustomMessageBox($"The request to the endpoint timed out. Please try again or increase the timeout setting.")
                                    Catch ex As LlmTransientTransportException
                                        Throw
                                    Catch ex As System.Exception When Not ct.IsCancellationRequested
                                        If propagateFailure Then Throw
                                        If context.INI_APIDebug Then WriteDebugError("Response from the endpoint resulted in an error.", Endpoint, requestBody, "", ex)
                                        If splash IsNot Nothing Then splash.Close()
                                        If Not Hidesplash Then ShowCustomMessageBox($"The response from the endpoint resulted in an error: {ex.Message}")
                                    End Try
                                End Using
                            End Using
                        Catch ex As System.OperationCanceledException
                            If splash IsNot Nothing Then splash.ThrowIfFailed()
                            If cancellationToken.IsCancellationRequested OrElse
                               System.Threading.Interlocked.CompareExchange(splashCancelRequested, 0, 0) <> 0 Then
                                Throw New System.OperationCanceledException("LLM request canceled by caller.", ex, cancellationToken)
                            End If

                            Throw New System.TimeoutException(
                                $"LLM request timed out after the effective attempt limit of {lastAttemptTimeoutMilliseconds} ms (configured: {TimeoutValue} ms).",
                                ex)
                        Finally
                            ' Stop the attempt timer; the outer Finally owns CTS disposal.
                            cts.CancelAfter(System.Threading.Timeout.Infinite)
                            If splash IsNot Nothing Then splash.Close()
                        End Try

                        GoTo PostProcess
                    End If

                    ' === Standard JSON path: use WebRequest ===

                    Try
                        ' Send the request.
                        Try

                            Dim maxRetries As Integer = transportRetryPolicy.MaxRetries
                            Dim responseText As String = ""
                            Dim lastContentType As String = Nothing
                            Dim pendingRetryDelayMs As Integer = 0
                            Dim cumulativeRetryDelayMs As Integer = 0
                            Dim lastTransientStatusCode As System.Int32 = 0

                            For attempt As Integer = 0 To maxRetries
                                ' On retries, wait the specified delay before sending a new request.
                                If attempt > 0 Then
                                    prepareForTransientRetryDelay(pendingRetryDelayMs)
                                    If pendingRetryDelayMs > 0 Then
                                        Await System.Threading.Tasks.Task.Delay(pendingRetryDelayMs, ct)
                                        cumulativeRetryDelayMs += pendingRetryDelayMs
                                    End If

                                    If transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended AndAlso
                                       LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                                           transportRetryPolicy.MaxTransientFailureWallClockMilliseconds) <= 0 Then
                                        Return ThrowOrReportTransientTransportExhausted(
                                            context,
                                            lastTransientStatusCode,
                                            attempt,
                                            maxRetries + 1,
                                            Endpoint,
                                            requestBody,
                                            Hidesplash,
                                            ToolExecution,
                                            transportRetryPolicy.Profile)
                                    End If
                                End If

                                restartCountdownAndTimeout(Nothing)

                                If context.INI_APIDebug Then
                                    If useGetMethod Then
                                        Debug.WriteLine($"SENT TO API as GET ({Endpoint}):{Environment.NewLine}{String.Empty}")
                                    Else
                                        Debug.WriteLine($"SENT TO API ({Endpoint}):{Environment.NewLine}{requestBody}")
                                        Try
                                            Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                                            Dim debugFilePath As String = System.IO.Path.Combine(desktopPath, "RI_Debug_Sent.json")
                                            System.IO.File.WriteAllText(debugFilePath, requestBody)
                                        Catch
                                            ' Silent fail
                                        End Try
                                    End If
                                End If

                                Dim result = Await SendViaWebRequestAsync(
                                    Endpoint,
                                    If(useGetMethod, "GET", "POST"),
                                    HeaderA,
                                    HeaderB,
                                    requestBody,
                                    TimeoutValue,
                                    ct).ConfigureAwait(False)

                                lastContentType = result.ContentType

                                If result.StatusCode >= 200 AndAlso result.StatusCode < 300 Then
                                    responseText = result.Body
                                    Exit For

                                ElseIf IsTransientTransportStatusCode(result.StatusCode) Then
                                    lastTransientStatusCode = result.StatusCode
                                    LlmTransportRetryPolicyScope.NoteTransientFailure(
                                        transportRetryPolicy.MaxTransientFailureWallClockMilliseconds)
                                    LlmTransportRetryPolicyScope.ReportTransientAttempt(transportRetryPolicy.Profile, result.StatusCode, attempt + 1, maxRetries + 1, -1)

                                    If attempt = maxRetries OrElse
                                       (transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended AndAlso
                                        LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                                            transportRetryPolicy.MaxTransientFailureWallClockMilliseconds) <= 0) Then
                                        Return ThrowOrReportTransientTransportExhausted(
                                            context,
                                            result.StatusCode,
                                            attempt + 1,
                                            maxRetries + 1,
                                            Endpoint,
                                            requestBody,
                                            Hidesplash,
                                            ToolExecution,
                                            transportRetryPolicy.Profile)
                                    End If

                                    pendingRetryDelayMs = GetBoundedTransientRetryDelayMilliseconds(
                                        result.RetryAfterMilliseconds,
                                        attempt,
                                        cumulativeRetryDelayMs,
                                        transportRetryPolicy)
                                    LlmTransportRetryPolicyScope.ReportTransientAttempt(transportRetryPolicy.Profile, result.StatusCode, attempt + 1, maxRetries + 1, pendingRetryDelayMs)
                                    Continue For
                                Else
                                    If propagateFailure Then Throw New System.IO.IOException("The model endpoint returned HTTP " & CInt(result.StatusCode).ToString() & ". Check the model connection and service limits.")
                                    Dim errMsg As String = $"HTTP Error {result.StatusCode} when accessing the LLM endpoint: {result.Body}"
                                    System.Diagnostics.Debug.WriteLine($"[LLM FATAL] " & errMsg)
                                    If context.INI_APIDebug Then WriteDebugError(errMsg, Endpoint, requestBody, result.Body)
                                    If Not Hidesplash Then ShowCustomMessageBox(errMsg)
                                    Return ""
                                End If
                            Next

                            restartCountdownAndTimeout("Waiting for the AI to respond...")

                            If context.INI_APIDebug Then
                                Debug.WriteLine($"RECEIVED FROM API:{Environment.NewLine}{responseText}")
                                Try
                                    Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                                    Dim debugFilePath As String = System.IO.Path.Combine(desktopPath, "RI_Debug_Received.json")
                                    System.IO.File.WriteAllText(debugFilePath, responseText)
                                Catch
                                    ' Silent fail
                                End Try
                            End If

                            ' Normalize/validate response BEFORE JSON parse.
                            Dim respTrim As String = If(responseText, String.Empty)

                            ' SSE normalization: drop keepalive/comment lines starting with ":" and unwrap "data:" frames.
                            Dim sseProbe As String = respTrim.TrimStart()
                            If sseProbe.StartsWith(":", StringComparison.Ordinal) OrElse sseProbe.StartsWith("data:", StringComparison.OrdinalIgnoreCase) Then
                                Dim sb As New System.Text.StringBuilder()
                                Dim lfNormalized As String = respTrim.Replace(vbCrLf, vbLf)
                                Dim parts As String() = lfNormalized.Split(New String() {vbLf}, StringSplitOptions.None)

                                For Each raw In parts
                                    Dim t As String = If(raw, String.Empty).Trim()
                                    If t.Length = 0 Then Continue For

                                    If t.StartsWith(":", StringComparison.Ordinal) Then
                                        Continue For
                                    End If

                                    If t.StartsWith("data:", StringComparison.OrdinalIgnoreCase) Then
                                        Dim payload As String = t.Substring(5).Trim()
                                        If payload.Length > 0 AndAlso Not payload.Equals("[DONE]", StringComparison.OrdinalIgnoreCase) Then
                                            sb.Append(payload)
                                        End If
                                        Continue For
                                    End If

                                    sb.AppendLine(raw)
                                Next

                                responseText = sb.ToString().Trim()
                            End If

                            respTrim = If(responseText, String.Empty).TrimStart()

                            If String.IsNullOrWhiteSpace(respTrim) Then
                                If context.INI_APIDebug Then WriteDebugError("Empty response from the endpoint.", Endpoint, requestBody)
                                If Not Hidesplash Then ShowCustomMessageBox("Empty response from the endpoint.")
                                Return ""
                            End If

                            If Not (respTrim.StartsWith("{") OrElse respTrim.StartsWith("[")) Then
                                Dim preview As String = If(respTrim.Length > 400, respTrim.Substring(0, 400) & "...", respTrim)
                                Dim errMsg As String = $"Endpoint returned non‑JSON (Content-Type={lastContentType}). First bytes: {preview}"
                                If context.INI_APIDebug Then WriteDebugError(errMsg, Endpoint, requestBody, respTrim)
                                If Not Hidesplash Then ShowCustomMessageBox(errMsg)
                                Return ""
                            End If

                            ' Process the response.
                            Dim root As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JToken.Parse(responseText)
                            LogTokenSpending(root, TokenCountString, AddUserPrompt)

                            If multiCall Then

                                ' 1) Split all keys and extract values from the POST response.
                                Dim keys() As String = postResponseKey.Split(New String() {sep2}, StringSplitOptions.None)
                                Dim extracted As New Dictionary(Of String, String)

                                For Each key As String In keys
                                    Dim val As String = CType(root, Newtonsoft.Json.Linq.JObject).SelectToken(key)?.ToString()
                                    If String.IsNullOrEmpty(val) Then
                                        Throw New System.Exception($"POST response contains no value for '{key}'.")
                                    End If
                                    extracted(key) = val
                                Next

                                ' 2) Fill placeholders in GET endpoint.
                                Dim rawGetEndpoint As String = getEndpointTemplate
                                rawGetEndpoint = rawGetEndpoint.Replace("{model}", ModelValue)
                                rawGetEndpoint = rawGetEndpoint.Replace("{ownsessionid}", OwnSessionID)
                                rawGetEndpoint = rawGetEndpoint.Replace("{apikey}", If(UseSecondAPI, context.DecodedAPI_2, context.DecodedAPI))
                                For Each kvp As KeyValuePair(Of String, String) In extracted
                                    rawGetEndpoint = rawGetEndpoint.Replace("{" & kvp.Key & "}", kvp.Value)
                                Next

                                ' 3) Fill placeholders in optional GET body.
                                Dim rawGetBody As String = getAPICallTemplate
                                If Not String.IsNullOrWhiteSpace(rawGetBody) Then
                                    rawGetBody = rawGetBody.Replace("{model}", ModelValue)
                                    rawGetBody = rawGetBody.Replace("{ownsessionid}", OwnSessionID)
                                    rawGetBody = rawGetBody.Replace("{apikey}", If(UseSecondAPI, context.DecodedAPI_2, context.DecodedAPI))
                                    For Each kvp As KeyValuePair(Of String, String) In extracted
                                        rawGetBody = rawGetBody.Replace("{" & kvp.Key & "}", kvp.Value)
                                    Next
                                End If

                                ValidateIsolatedSerializedRequestBudget(context, rawGetEndpoint, rawGetBody)
                                If context.INI_APIDebug Then
                                    Debug.WriteLine($"SENT TO API as GET ({rawGetEndpoint}):{Environment.NewLine}{rawGetBody}")
                                    Try
                                        Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                                        Dim debugFilePath As String = System.IO.Path.Combine(desktopPath, "RI_Debug_Sent_Get.json")
                                        System.IO.File.WriteAllText(debugFilePath, rawGetBody)
                                    Catch
                                        ' Silent fail
                                    End Try
                                End If

                                restartCountdownAndTimeout(Nothing)

                                ' 4) Send GET request via WebRequest.
                                Dim getResponseText As String = ""
                                Dim getPendingRetryDelayMs As Integer = 0
                                Dim getCumulativeRetryDelayMs As Integer = 0
                                Dim getLastTransientStatusCode As System.Int32 = 0

                                For getAttempt As Integer = 0 To transportRetryPolicy.MaxRetries
                                    If getAttempt > 0 AndAlso getPendingRetryDelayMs > 0 Then
                                        prepareForTransientRetryDelay(getPendingRetryDelayMs)
                                        Await System.Threading.Tasks.Task.Delay(getPendingRetryDelayMs, ct)
                                        getCumulativeRetryDelayMs += getPendingRetryDelayMs
                                    End If

                                    If getAttempt > 0 AndAlso
                                       transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended AndAlso
                                       LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                                           transportRetryPolicy.MaxTransientFailureWallClockMilliseconds) <= 0 Then
                                        Return ThrowOrReportTransientTransportExhausted(
                                            context,
                                            getLastTransientStatusCode,
                                            getAttempt,
                                            transportRetryPolicy.MaxRetries + 1,
                                            rawGetEndpoint,
                                            rawGetBody,
                                            Hidesplash,
                                            ToolExecution,
                                            transportRetryPolicy.Profile)
                                    End If

                                    restartCountdownAndTimeout(Nothing)

                                    Dim getResult = Await SendViaWebRequestAsync(
                                        rawGetEndpoint, "GET", HeaderA, HeaderB,
                                        rawGetBody, TimeoutValue, ct).ConfigureAwait(False)

                                    If getResult.StatusCode >= 200 AndAlso getResult.StatusCode < 300 Then
                                        getResponseText = getResult.Body
                                        Exit For
                                    End If

                                    If IsTransientTransportStatusCode(getResult.StatusCode) Then
                                        getLastTransientStatusCode = getResult.StatusCode
                                        LlmTransportRetryPolicyScope.NoteTransientFailure(
                                            transportRetryPolicy.MaxTransientFailureWallClockMilliseconds)
                                        LlmTransportRetryPolicyScope.ReportTransientAttempt(transportRetryPolicy.Profile, getResult.StatusCode, getAttempt + 1, transportRetryPolicy.MaxRetries + 1, -1)

                                        If getAttempt = transportRetryPolicy.MaxRetries OrElse
                                           (transportRetryPolicy.Profile = LlmTransportRetryProfile.Unattended AndAlso
                                            LlmTransportRetryPolicyScope.GetRemainingTransientFailureBudgetMilliseconds(
                                                transportRetryPolicy.MaxTransientFailureWallClockMilliseconds) <= 0) Then
                                            Return ThrowOrReportTransientTransportExhausted(
                                                context,
                                                getResult.StatusCode,
                                                getAttempt + 1,
                                                transportRetryPolicy.MaxRetries + 1,
                                                rawGetEndpoint,
                                                rawGetBody,
                                                Hidesplash,
                                                ToolExecution,
                                                transportRetryPolicy.Profile)
                                        End If

                                        getPendingRetryDelayMs = GetBoundedTransientRetryDelayMilliseconds(
                                            getResult.RetryAfterMilliseconds,
                                            getAttempt,
                                            getCumulativeRetryDelayMs,
                                            transportRetryPolicy)
                                        LlmTransportRetryPolicyScope.ReportTransientAttempt(transportRetryPolicy.Profile, getResult.StatusCode, getAttempt + 1, transportRetryPolicy.MaxRetries + 1, getPendingRetryDelayMs)
                                        Continue For
                                    End If

                                    Throw New System.Exception($"HTTP GET Error {getResult.StatusCode}: {getResult.Body}")
                                Next

                                If context.INI_APIDebug Then
                                    Debug.WriteLine($"RECEIVED FROM API (GET):{Environment.NewLine}{getResponseText}")
                                    Try
                                        Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                                        Dim debugFilePath As String = System.IO.Path.Combine(desktopPath, "RI_Debug_Received_GET.json")
                                        System.IO.File.WriteAllText(debugFilePath, getResponseText)
                                    Catch
                                        ' Silent fail
                                    End Try
                                End If

                                ' 5) Process GET response using the same extraction logic as POST-only mode.
                                Dim root2 As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JToken.Parse(getResponseText)

                                Select Case root2.Type
                                    Case Newtonsoft.Json.Linq.JTokenType.Object
                                        Dim obj2 As Newtonsoft.Json.Linq.JObject = CType(root2, Newtonsoft.Json.Linq.JObject)
                                        Returnvalue = HandleObject(obj2, getResponseKey, getResponseText, RKMode, DetectToolCall, binaryOutputDirectory, Hidesplash, propagateFailure)

                                    Case Newtonsoft.Json.Linq.JTokenType.Array
                                        ' If template has a loop, process entire array at once
                                        Dim hasLoop = Regex.IsMatch(ResponseKey, "\{\%\s*for\s+", RegexOptions.Singleline)
                                        If hasLoop Then
                                            ' Pass entire response to template formatter which will handle the array
                                            Returnvalue = JsonTemplateFormatter.FormatJsonWithTemplate(responseText, ResponseKey)
                                        Else
                                            ' Legacy behavior: process each item separately
                                            For Each item As Newtonsoft.Json.Linq.JToken In CType(root, Newtonsoft.Json.Linq.JArray)
                                                If item.Type = Newtonsoft.Json.Linq.JTokenType.Object Then
                                                    Returnvalue &= HandleObject(CType(item, Newtonsoft.Json.Linq.JObject),
                                                    ResponseKey, responseText, RKMode, DetectToolCall, binaryOutputDirectory, Hidesplash, propagateFailure)
                                                End If
                                            Next
                                        End If

                                    Case Else
                                        Dim errMsg As String = $"Unexpected JSON root type: {root2.Type} ({getResponseText})"
                                        If context.INI_APIDebug Then WriteDebugError(errMsg, rawGetEndpoint, rawGetBody, getResponseText)
                                        If Not Hidesplash Then ShowCustomMessageBox(errMsg)
                                End Select

                            Else
                                ' POST-only processing.

                                ' Safely bypass HandleObject for float array extraction if ResponseKey dictates
                                If Not String.IsNullOrEmpty(ResponseKey) AndAlso ResponseKey.StartsWith("array:", StringComparison.OrdinalIgnoreCase) Then
                                    ' Strip "array:" prefix (e.g., leaving "data.0.embedding" or "predictions[0].embeddings.values")
                                    Dim arrayPath As String = ResponseKey.Substring(6).Trim()

                                    ' Replace dot notation integers with bracket notation to help SelectToken
                                    arrayPath = System.Text.RegularExpressions.Regex.Replace(arrayPath, "\.(\d+)", "[$1]")

                                    Dim arrayToken As Newtonsoft.Json.Linq.JToken = root.SelectToken(arrayPath)
                                    If arrayToken IsNot Nothing AndAlso arrayToken.Type = Newtonsoft.Json.Linq.JTokenType.Array Then
                                        ' Convert the float array to a pipe-separated string (immune to culture commas)
                                        Dim floats As New List(Of String)()
                                        For Each t In arrayToken
                                            floats.Add(t.Value(Of Single)().ToString(System.Globalization.CultureInfo.InvariantCulture))
                                        Next

                                        Dim resultString As String = String.Join("|", floats)
                                        If context.INI_APIDebug Then
                                            System.Diagnostics.Debug.WriteLine($"[Array Extractor] Target Path: '{arrayPath}'")
                                            System.Diagnostics.Debug.WriteLine($"[Array Extractor] Extracted {floats.Count} float nodes.")
                                            System.Diagnostics.Debug.WriteLine($"[Array Extractor] Value Preview: {If(resultString.Length > 100, resultString.Substring(0, 100) & "...", resultString)}")
                                        End If

                                        Return resultString
                                    Else
                                        If context.INI_APIDebug Then WriteDebugError("Expected JSON array at path: " & arrayPath, Endpoint, requestBody, responseText)
                                        Return ""
                                    End If
                                End If

                                Select Case root.Type
                                    Case Newtonsoft.Json.Linq.JTokenType.Object
                                        Dim jsonObject As Newtonsoft.Json.Linq.JObject = CType(root, Newtonsoft.Json.Linq.JObject)
                                        Returnvalue = HandleObject(jsonObject, ResponseKey, responseText, RKMode, DetectToolCall, binaryOutputDirectory, Hidesplash, propagateFailure)

                                    Case Newtonsoft.Json.Linq.JTokenType.Array
                                        ' If template has a loop, process entire array at once
                                        Dim hasLoop = Regex.IsMatch(ResponseKey, "\{\%\s*for\s+", RegexOptions.Singleline)
                                        If hasLoop Then
                                            ' Pass entire response to template formatter which will handle the array
                                            Returnvalue = JsonTemplateFormatter.FormatJsonWithTemplate(responseText, ResponseKey)
                                        Else
                                            ' Legacy behavior: process each item separately
                                            For Each item As Newtonsoft.Json.Linq.JToken In CType(root, Newtonsoft.Json.Linq.JArray)
                                                If item.Type = Newtonsoft.Json.Linq.JTokenType.Object Then
                                                    Returnvalue &= HandleObject(CType(item, Newtonsoft.Json.Linq.JObject),
                                                        ResponseKey, responseText, RKMode, DetectToolCall, binaryOutputDirectory, Hidesplash, propagateFailure)
                                                End If
                                            Next
                                        End If

                                    Case Else
                                        Dim errMsg As String = $"Unexpected JSON root type: {root.Type} ({responseText})"
                                        If context.INI_APIDebug Then WriteDebugError(errMsg, Endpoint, requestBody, responseText)
                                        If Not Hidesplash Then ShowCustomMessageBox(errMsg)
                                End Select
                            End If
                        Catch ex As LlmTransientTransportException
                            Throw
                        Catch ex As SemanticSearchRequestBudgetException
                            Throw
                        Catch ex As System.Net.WebException When Not ct.IsCancellationRequested
                            If propagateFailure Then Throw
                            If context.INI_APIDebug Then WriteDebugError("HTTP request exception when accessing the LLM endpoint (2).", Endpoint, requestBody, "", ex)
                            If Not Hidesplash Then ShowCustomMessageBox($"An HTTP request exception occurred: {ex.Message} when accessing the LLM endpoint (2).")
                        Catch ex As TaskCanceledException When ct.IsCancellationRequested
                            Throw New OperationCanceledException(ct)
                        Catch ex As TaskCanceledException When Not ct.IsCancellationRequested
                            If propagateFailure Then Throw New System.TimeoutException("The model request timed out.", ex)
                            If context.INI_APIDebug Then WriteDebugError("Request to the endpoint timed out.", Endpoint, requestBody, "", ex)
                            If splash IsNot Nothing Then splash.Close()
                            If Not Hidesplash Then ShowCustomMessageBox($"The request to the endpoint timed out. Please try again or increase the timeout setting.")
                        Catch ex As System.Exception When Not ct.IsCancellationRequested
                            If propagateFailure Then Throw
                            If context.INI_APIDebug Then WriteDebugError("Response from the endpoint resulted in an error.", Endpoint, requestBody, "", ex)
                            If splash IsNot Nothing Then splash.Close()
                            If Not Hidesplash Then ShowCustomMessageBox($"The response from the endpoint resulted in an error: {ex.Message}")
                        End Try
                    Catch ex As System.OperationCanceledException
                        If splash IsNot Nothing Then splash.ThrowIfFailed()
                        If cancellationToken.IsCancellationRequested OrElse
                           System.Threading.Interlocked.CompareExchange(splashCancelRequested, 0, 0) <> 0 Then
                            Throw New System.OperationCanceledException("LLM request canceled by caller.", ex, cancellationToken)
                        End If

                        Throw New System.TimeoutException(
                            $"LLM request timed out after the effective attempt limit of {lastAttemptTimeoutMilliseconds} ms (configured: {TimeoutValue} ms).",
                            ex)
                    Finally
                        ' Stop the attempt timer; the outer Finally owns CTS disposal.
                        cts.CancelAfter(System.Threading.Timeout.Infinite)
                        If splash IsNot Nothing Then splash.Close()
                    End Try

PostProcess:
                    If splash IsNot Nothing Then splash.ThrowIfFailed()
                    If context.INI_DoubleS Then
                        Returnvalue = ApplyDoubleSForPresentation(Returnvalue)
                    End If
                    If context.INI_NoDash Then
                        Returnvalue = System.Text.RegularExpressions.Regex.Replace(
                                            Returnvalue,
                                            "([A-Za-z0-9,])\s*—\s*([A-Za-z0-9])",
                                            "$1 – $2"
                                        )
                    End If
                    If context.INI_Clean Then
                        Returnvalue = System.Text.RegularExpressions.Regex.Replace(
                                        Returnvalue,
                                        "(?<=\S) {2,}",
                                        " "
                                    )
                        Returnvalue = RemoveHiddenMarkers(Returnvalue)
                    End If

                    If NoThink Then

                        If Not String.IsNullOrEmpty(Returnvalue) Then
                            Dim tag As String = "</THINK>"
                            Dim idx As Integer = Returnvalue.LastIndexOf(tag, StringComparison.OrdinalIgnoreCase)
                            If idx >= 0 Then
                                Dim startPos As Integer = idx + tag.Length
                                If startPos >= Returnvalue.Length Then
                                    Returnvalue = String.Empty
                                Else
                                    ' Remove everything up to and including the last </THINK>,
                                    ' then strip any leading CR/LF/whitespace before the real text.
                                    Returnvalue = Returnvalue.Substring(startPos).TrimStart()
                                End If
                            End If
                        End If

                    End If

                    If AnonActive Then Returnvalue = ReidentifyText(Returnvalue)

                    Return Returnvalue

                Catch ex As Global.SharedLibrary.SharedLibrary.SplashScreenCountDown.SplashDisplayException
                    ' The controller has logged technical details. Do not continue an
                    ' interactive request without its expected progress/ESC surface.
                    If context.INI_APIDebug Then WriteDebugError("Progress display unavailable.", "", "", "", ex)
                    If Not Hidesplash Then ShowCustomMessageBox(ex.Message)
                    Throw New System.OperationCanceledException("The request was stopped because the progress window was unavailable.", ex)

                Catch ex As System.TimeoutException
                    Throw

                Catch ex As System.OperationCanceledException
                    Throw

                Catch ex As LlmTransientTransportException
                    Throw

                Catch ex As SemanticSearchRequestBudgetException
                    Throw

                Catch ex As System.Exception
                    If propagateFailure Then Throw
                    If IsHeadlessExecution Then Throw

#If DEBUG Then
                    Debug.WriteLine("Error: " & ex.Message)
                    Debug.WriteLine("Stacktrace: " & ex.StackTrace)

                    System.Diagnostics.Debugger.Break()
#End If

                    If context.INI_APIDebug Then WriteDebugError("Unexpected error when accessing the LLM endpoint.", "", "", "", ex)
                    If Not Hidesplash Then ShowCustomMessageBox($"An unexpected error occurred when accessing the LLM endpoint: {ex.Message}") Else Return $"An unexpected error occurred when accessing the LLM endpoint: {ex.Message}"
                    Return ""
                Finally
                    ' Covers early validation failures, startup failure, both transport
                    ' paths and normal completion. Close is non-blocking/idempotent.
                    If splash IsNot Nothing Then
                        If splashCancelHandler IsNot Nothing Then RemoveHandler splash.CancelRequested, splashCancelHandler
                        splash.Dispose()
                    End If
                    If cts IsNot Nothing Then cts.Dispose()
                End Try
            Finally
                If requestFailureScope IsNot Nothing Then requestFailureScope.Dispose()
                If requestProfileScope IsNot Nothing Then requestProfileScope.Dispose()
                If backgroundScope IsNot Nothing Then backgroundScope.Dispose()
                If isolatedGate Is Nothing Then
                    Agents.AgentGate.Release()
                Else
                    isolatedGate.Release()
                End If
            End Try
        End Function



        ''' <summary>
        ''' Sends an HTTP request using <see cref="System.Net.HttpWebRequest"/> as a fallback
        ''' for providers that are incompatible with <see cref="System.Net.Http.HttpClient"/>.
        ''' </summary>
        Private Shared Async Function SendViaWebRequestAsync(
        endpoint As String,
        method As String,
        headerA As String,
        headerB As String,
        requestBody As String,
        timeoutMs As Long,
        ct As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of (StatusCode As Integer, Body As String, ContentType As String, RetryAfterMilliseconds As Integer))

            Dim req As System.Net.HttpWebRequest = DirectCast(System.Net.WebRequest.Create(endpoint), System.Net.HttpWebRequest)

            req.Method = method
            req.Timeout = CInt(System.Math.Min(System.Int32.MaxValue, System.Math.Max(1L, timeoutMs)))
            req.ReadWriteTimeout = req.Timeout
            req.AutomaticDecompression = System.Net.DecompressionMethods.GZip Or System.Net.DecompressionMethods.Deflate

            ' Important for incompatible/legacy receivers.
            req.ContentType = "application/json; charset=utf-8"
            req.Accept = "application/json"
            req.ServicePoint.Expect100Continue = False
            req.KeepAlive = True
            req.ProtocolVersion = System.Net.HttpVersion.Version11

            ' Apply headers using the same ¦-separated format.
            If Not System.String.IsNullOrWhiteSpace(headerA) AndAlso Not System.String.IsNullOrWhiteSpace(headerB) Then
                Dim sep As String = "¦"
                Dim names() As String = headerA.Split(New String() {sep}, System.StringSplitOptions.None)
                Dim values() As String = headerB.Split(New String() {sep}, System.StringSplitOptions.None)
                Dim count As Integer = System.Math.Min(names.Length, values.Length)

                For i As Integer = 0 To count - 1
                    Dim hName As String = names(i).Trim()
                    Dim hValue As String = values(i).Trim()

                    If System.String.IsNullOrWhiteSpace(hName) OrElse System.String.IsNullOrWhiteSpace(hValue) Then
                        Continue For
                    End If

                    If hName.Equals("Authorization", System.StringComparison.OrdinalIgnoreCase) Then
                        req.Headers("Authorization") = hValue
                    ElseIf hName.Equals("Content-Type", System.StringComparison.OrdinalIgnoreCase) Then
                        req.ContentType = hValue
                    ElseIf hName.Equals("Accept", System.StringComparison.OrdinalIgnoreCase) Then
                        req.Accept = hValue
                    Else
                        req.Headers(hName) = hValue
                    End If
                Next
            End If

            ' GetRequestStreamAsync(), GetResponseAsync() and StreamReader.ReadToEndAsync()
            ' do not reliably observe CancellationToken directly in .NET Framework.
            ' Therefore the token aborts the underlying HttpWebRequest.
            Dim ctRegistration As System.Threading.CancellationTokenRegistration =
        ct.Register(
            Sub()
                Try
                    req.Abort()
                Catch
                End Try
            End Sub)

            Try
                ct.ThrowIfCancellationRequested()

                ' Write request body for POST.
                If method.Equals("POST", System.StringComparison.OrdinalIgnoreCase) AndAlso
           Not System.String.IsNullOrEmpty(requestBody) Then

                    Dim bodyBytes As Byte() = System.Text.Encoding.UTF8.GetBytes(requestBody)
                    req.ContentLength = bodyBytes.Length

                    Try
                        Using reqStream As System.IO.Stream = Await req.GetRequestStreamAsync().ConfigureAwait(False)
                            ct.ThrowIfCancellationRequested()
                            Await reqStream.WriteAsync(bodyBytes, 0, bodyBytes.Length, ct).ConfigureAwait(False)
                        End Using

                    Catch ex As System.OperationCanceledException When ct.IsCancellationRequested
                        Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled while writing the request body.", ex)

                    Catch webEx As System.Net.WebException When IsCancellationWebException(webEx, ct)
                        Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled while opening or writing the request stream.", webEx)
                    End Try
                End If

                ct.ThrowIfCancellationRequested()

                Dim caughtWebEx As System.Net.WebException = Nothing

                Try
                    Using resp As System.Net.HttpWebResponse =
                DirectCast(Await req.GetResponseAsync().ConfigureAwait(False), System.Net.HttpWebResponse)

                        ct.ThrowIfCancellationRequested()

                        Dim responseBody As String

                        Using sr As New System.IO.StreamReader(resp.GetResponseStream(), System.Text.Encoding.UTF8)
                            responseBody = Await sr.ReadToEndAsync().ConfigureAwait(False)
                        End Using

                        ct.ThrowIfCancellationRequested()

                        Return (
                            CInt(resp.StatusCode),
                            responseBody,
                            resp.ContentType,
                            ParseRetryAfterMilliseconds(resp.Headers("Retry-After")))
                    End Using

                Catch webEx As System.Net.WebException When IsCancellationWebException(webEx, ct)
                    Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled while waiting for the response.", webEx)

                Catch ioEx As System.IO.IOException When ct.IsCancellationRequested
                    Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled while reading the response.", ioEx)

                Catch objEx As System.ObjectDisposedException When ct.IsCancellationRequested
                    Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled while reading the response.", objEx)

                Catch webEx As System.Net.WebException When webEx.Response IsNot Nothing
                    caughtWebEx = webEx
                End Try

                ' Handle HTTP error responses outside the Catch block,
                ' because Await is problematic in Catch blocks in older VB.NET / .NET Framework contexts.
                If caughtWebEx IsNot Nothing Then
                    Dim errResp As System.Net.HttpWebResponse = TryCast(caughtWebEx.Response, System.Net.HttpWebResponse)

                    If errResp IsNot Nothing Then
                        Using errResp
                            ct.ThrowIfCancellationRequested()

                            Dim errBody As String

                            Try
                                Using sr As New System.IO.StreamReader(errResp.GetResponseStream(), System.Text.Encoding.UTF8)
                                    errBody = Await sr.ReadToEndAsync().ConfigureAwait(False)
                                End Using

                            Catch ioEx As System.IO.IOException When ct.IsCancellationRequested
                                Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled while reading the error response.", ioEx)

                            Catch objEx As System.ObjectDisposedException When ct.IsCancellationRequested
                                Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled while reading the error response.", objEx)
                            End Try

                            ct.ThrowIfCancellationRequested()

                            Return (
                                CInt(errResp.StatusCode),
                                errBody,
                                errResp.ContentType,
                                ParseRetryAfterMilliseconds(errResp.Headers("Retry-After")))
                        End Using
                    End If

                    Throw caughtWebEx
                End If

                Throw New System.Net.WebException("Request failed with no response.")

            Catch webEx As System.Net.WebException When IsCancellationWebException(webEx, ct)
                Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled.", webEx)

            Catch ioEx As System.IO.IOException When ct.IsCancellationRequested
                Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled.", ioEx)

            Catch objEx As System.ObjectDisposedException When ct.IsCancellationRequested
                Throw New System.Threading.Tasks.TaskCanceledException("The HTTP request was canceled.", objEx)

            Finally
                ctRegistration.Dispose()
            End Try
        End Function

        Private Shared Function IsCancellationWebException(
        webEx As System.Net.WebException,
        ct As System.Threading.CancellationToken) As Boolean

            Return ct.IsCancellationRequested OrElse
           webEx.Status = System.Net.WebExceptionStatus.RequestCanceled
        End Function



        ''' <summary>
        ''' Sends an HTTP request using <see cref="System.Net.HttpWebRequest"/> as a fallback
        ''' for providers that are incompatible with <see cref="System.Net.Http.HttpClient"/>.
        ''' </summary>
        Private Shared Async Function oldSendViaWebRequestAsync(
            endpoint As String,
            method As String,
            headerA As String,
            headerB As String,
            requestBody As String,
            timeoutMs As Long,
            ct As System.Threading.CancellationToken) As Task(Of (StatusCode As Integer, Body As String, ContentType As String))

            Dim req As System.Net.HttpWebRequest = DirectCast(System.Net.WebRequest.Create(endpoint), System.Net.HttpWebRequest)
            req.Method = method
            req.Timeout = CInt(timeoutMs)
            req.ReadWriteTimeout = CInt(timeoutMs)
            req.AutomaticDecompression = System.Net.DecompressionMethods.GZip Or System.Net.DecompressionMethods.Deflate
            req.ContentType = "application/json; charset=utf-8"
            req.Accept = "application/json"
            req.ServicePoint.Expect100Continue = False
            req.KeepAlive = True
            req.ProtocolVersion = System.Net.HttpVersion.Version11

            ' Apply headers using the same ¦-separated format.
            If Not String.IsNullOrWhiteSpace(headerA) AndAlso Not String.IsNullOrWhiteSpace(headerB) Then
                Dim sep As String = "¦"
                Dim names() As String = headerA.Split(New String() {sep}, StringSplitOptions.None)
                Dim values() As String = headerB.Split(New String() {sep}, StringSplitOptions.None)
                Dim count As Integer = Math.Min(names.Length, values.Length)
                For i As Integer = 0 To count - 1
                    Dim hName As String = names(i).Trim()
                    Dim hValue As String = values(i).Trim()
                    If String.IsNullOrWhiteSpace(hName) OrElse String.IsNullOrWhiteSpace(hValue) Then Continue For
                    If hName.Equals("Authorization", StringComparison.OrdinalIgnoreCase) Then
                        req.Headers("Authorization") = hValue
                    ElseIf hName.Equals("Content-Type", StringComparison.OrdinalIgnoreCase) Then
                        req.ContentType = hValue
                    ElseIf hName.Equals("Accept", StringComparison.OrdinalIgnoreCase) Then
                        req.Accept = hValue
                    Else
                        req.Headers(hName) = hValue
                    End If
                Next
            End If

            ' Register cancellation token to abort the request.
            ' GetResponseAsync() / ReadToEndAsync() do not observe CancellationToken natively,
            ' so we abort the underlying HttpWebRequest which causes a WebException.
            Dim ctRegistration As System.Threading.CancellationTokenRegistration = ct.Register(
            Sub()
                Try
                    req.Abort()
                Catch
                End Try
            End Sub)

            Try
                ' Write request body for POST.
                If method.Equals("POST", StringComparison.OrdinalIgnoreCase) AndAlso Not String.IsNullOrEmpty(requestBody) Then
                    Dim bodyBytes As Byte() = System.Text.Encoding.UTF8.GetBytes(requestBody)
                    req.ContentLength = bodyBytes.Length
                    Using reqStream = Await req.GetRequestStreamAsync().ConfigureAwait(False)
                        Await reqStream.WriteAsync(bodyBytes, 0, bodyBytes.Length, ct).ConfigureAwait(False)
                    End Using
                End If

                ' Send and read response.
                ' Note: Await is not allowed in Catch blocks in VB.NET / .NET Framework,
                ' so we capture the WebException and handle it after the Try block.
                Dim caughtWebEx As System.Net.WebException = Nothing
                Try
                    Using resp As System.Net.HttpWebResponse = DirectCast(
                    Await req.GetResponseAsync().ConfigureAwait(False), System.Net.HttpWebResponse)

                        Dim responseBody As String
                        Using sr As New System.IO.StreamReader(resp.GetResponseStream(), System.Text.Encoding.UTF8)
                            responseBody = Await sr.ReadToEndAsync().ConfigureAwait(False)
                        End Using
                        Return (CInt(resp.StatusCode), responseBody, resp.ContentType)
                    End Using

                Catch webEx As System.Net.WebException When webEx.Status = System.Net.WebExceptionStatus.RequestCanceled
                    ' Safely throw generic TaskCanceled to be picked up cleanly by the outer loop
                    Throw New System.Threading.Tasks.TaskCanceledException()
                Catch webEx As System.Net.WebException When webEx.Response IsNot Nothing
                    caughtWebEx = webEx
                End Try

                ' Handle the error response outside the Catch block so we can use Await.
                If caughtWebEx IsNot Nothing Then
                    Dim errResp As System.Net.HttpWebResponse = DirectCast(caughtWebEx.Response, System.Net.HttpWebResponse)
                    Dim errBody As String
                    Using sr As New System.IO.StreamReader(errResp.GetResponseStream(), System.Text.Encoding.UTF8)
                        errBody = Await sr.ReadToEndAsync().ConfigureAwait(False)
                    End Using
                    Return (CInt(errResp.StatusCode), errBody, errResp.ContentType)
                End If

                ' Should not reach here, but just in case:
                Throw New System.Net.WebException("Request failed with no response.")

            Finally
                ctRegistration.Dispose()
            End Try
        End Function





        ''' <summary>
        ''' Redacts credential material before API debug content is persisted to disk.
        ''' This is enforced at the logging sink so callers cannot accidentally bypass it.
        ''' </summary>
        Private Shared Function RedactSensitiveDebugText(ByVal value As System.String) As System.String
            If System.String.IsNullOrEmpty(value) Then Return value

            Dim result As System.String = value

            result = System.Text.RegularExpressions.Regex.Replace(
                result,
                "(?i)(""(?:(?:authorization)|(?:access_token)|(?:refresh_token)|(?:client_secret)|(?:api[_-]?key)|(?:apikey)|(?:password)|(?:private_key))""\s*:\s*"")[^""]*("")",
                "$1[REDACTED]$2")

            result = System.Text.RegularExpressions.Regex.Replace(
                result,
                "(?im)(Authorization\s*:\s*)[^\r\n]+",
                "$1[REDACTED]")

            result = System.Text.RegularExpressions.Regex.Replace(
                result,
                "(?i)\bBearer\s+[A-Za-z0-9._~+\-/=]+",
                "Bearer [REDACTED]")

            result = System.Text.RegularExpressions.Regex.Replace(
                result,
                "(?i)((?:access_token|refresh_token|client_secret|api[_-]?key|apikey|password)=)[^&\s]+",
                "$1[REDACTED]")

            result = System.Text.RegularExpressions.Regex.Replace(
                result,
                "(?is)-----BEGIN(?: [A-Z0-9]+)? PRIVATE KEY-----.*?-----END(?: [A-Z0-9]+)? PRIVATE KEY-----",
                "[REDACTED PRIVATE KEY]")

            Return result
        End Function


        ''' <summary>
        ''' When API debug mode is active, appends a timestamped error entry (with endpoint, request body,
        ''' response text, exception details, and any additional context) to <c>RI_API_Log.txt</c> on the Desktop.
        ''' Silently ignores any I/O failures.
        ''' </summary>
        ''' <param name="errorMessage">Primary error description.</param>
        ''' <param name="endpoint">The endpoint URL that was called (may be empty).</param>
        ''' <param name="requestBody">The request body that was sent (may be empty).</param>
        ''' <param name="responseText">The raw response text received (may be empty).</param>
        ''' <param name="ex">Optional exception whose Message and StackTrace will be included.</param>
        Private Shared Sub WriteDebugError(errorMessage As String,
                                           Optional endpoint As String = "",
                                           Optional requestBody As String = "",
                                           Optional responseText As String = "",
                                           Optional ex As System.Exception = Nothing)
            Try
                Dim sb As New StringBuilder()
                sb.AppendLine("========== RED INK API LOG ==========")
                sb.AppendLine("Timestamp: " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture))
                sb.AppendLine("Error: " & If(RedactSensitiveDebugText(errorMessage), "(no message)"))
                If Not String.IsNullOrWhiteSpace(endpoint) Then
                    sb.AppendLine("Endpoint: " & RedactSensitiveDebugText(endpoint))
                End If
                If Not String.IsNullOrWhiteSpace(requestBody) Then
                    sb.AppendLine("Request Body:")
                    Dim safeRequestBody As System.String = RedactSensitiveDebugText(requestBody)
                    sb.AppendLine(If(safeRequestBody.Length > 8000, safeRequestBody.Substring(0, 8000) & "... (truncated)", safeRequestBody))
                End If
                If Not String.IsNullOrWhiteSpace(responseText) Then
                    sb.AppendLine("Response Text:")
                    Dim safeResponseText As System.String = RedactSensitiveDebugText(responseText)
                    sb.AppendLine(If(safeResponseText.Length > 8000, safeResponseText.Substring(0, 8000) & "... (truncated)", safeResponseText))
                End If
                If ex IsNot Nothing Then
                    sb.AppendLine("Exception Type: " & ex.GetType().FullName)
                    sb.AppendLine("Exception Message: " & RedactSensitiveDebugText(ex.Message))
                    If ex.StackTrace IsNot Nothing Then
                        sb.AppendLine("Stack Trace:")
                        sb.AppendLine(ex.StackTrace)
                    End If
                    If ex.InnerException IsNot Nothing Then
                        sb.AppendLine("Inner Exception: " & ex.InnerException.GetType().FullName & ": " & RedactSensitiveDebugText(ex.InnerException.Message))
                    End If
                End If
                sb.AppendLine("=======================================")
                sb.AppendLine()

                Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                Dim filePath As String = System.IO.Path.Combine(desktopPath, "RI_API_Log.txt")
                System.IO.File.AppendAllText(filePath, sb.ToString(), Encoding.UTF8)
            Catch
                ' Silent fail — debug logging must never disrupt the main flow.
            End Try
        End Sub





        ''' <summary>
        ''' Splits <paramref name="headerNames"/> and <paramref name="headerValues"/> on the "¦" separator
        ''' and adds each valid (non-empty) pair to <paramref name="headers"/>.
        ''' Pairs where either the name or value is empty/whitespace are silently skipped.
        ''' If the counts do not match, only the overlapping pairs are applied.
        ''' </summary>
        ''' <param name="headers">Target header collection (request or client default headers).</param>
        ''' <param name="headerNames">One or more header names separated by "¦".</param>
        ''' <param name="headerValues">One or more header values separated by "¦".</param>
        Private Shared Sub ApplyHeaders(headers As System.Net.Http.Headers.HttpHeaders, headerNames As String, headerValues As String)
            If String.IsNullOrWhiteSpace(headerNames) OrElse String.IsNullOrWhiteSpace(headerValues) Then Return

            Dim sep As String = "¦"

            Dim names() As String = headerNames.Split(New String() {sep}, StringSplitOptions.None)
            Dim values() As String = headerValues.Split(New String() {sep}, StringSplitOptions.None)

            Dim count As Integer = Math.Min(names.Length, values.Length)
            For i As Integer = 0 To count - 1
                Dim name As String = names(i).Trim()
                Dim value As String = values(i).Trim()
                If String.IsNullOrWhiteSpace(name) OrElse String.IsNullOrWhiteSpace(value) Then Continue For
                Try
                    ' Authorization must be set via the typed property; the generic Add() method
                    ' may silently reject Bearer tokens whose value trips the header parser.
                    If name.Equals("Authorization", StringComparison.OrdinalIgnoreCase) Then
                        Dim reqHeaders = TryCast(headers, System.Net.Http.Headers.HttpRequestHeaders)
                        If reqHeaders IsNot Nothing Then
                            ' Parse "Bearer <token>" or "Basic <token>" etc.
                            Dim spaceIdx As Integer = value.IndexOf(" "c)
                            If spaceIdx > 0 Then
                                reqHeaders.Authorization = New System.Net.Http.Headers.AuthenticationHeaderValue(
                                    value.Substring(0, spaceIdx),
                                    value.Substring(spaceIdx + 1).TrimStart())
                            Else
                                reqHeaders.Authorization = New System.Net.Http.Headers.AuthenticationHeaderValue(value)
                            End If
                            Continue For
                        End If
                    End If

                    If Not headers.Contains(name) Then
                        headers.Add(name, value)
                    End If
                Catch
                    ' Silently skip invalid header names/values (e.g. Content-Type must go on content headers).
                End Try
            Next
        End Sub

        ''' <summary>
        ''' Generates a GUID-based unique id string without separators (32 hex characters).
        ''' </summary>
        ''' <returns>A GUID string in "N" format; returns XdatetimeX if GUID generation fails.</returns>
        Public Shared Function GenerateUniqueId() As String
            Try
                Return System.Guid.NewGuid().ToString("N")
            Catch ex As System.Exception
                ' Fallback: timestamp + random (extremely unlikely path)
                Return DateTime.UtcNow.Ticks.ToString("X") & (New Random()).Next().ToString("X")
            End Try
        End Function

        ''' <summary>
        ''' Opens an editor window for the prompt log stored in settings and saves edits back to settings.
        ''' </summary>
        Public Shared Sub ShowAndEditPromptLog()
            Const MaxItems As Integer = PromptLogCap
            Const SepLine As String = "----- Prompt Entry Separator -----"

            Try
                ' 1) Get current log (ensure not Nothing)
                Dim log = My.Settings.PromptLog
                If log Is Nothing Then
                    log = New System.Collections.Specialized.StringCollection()
                    My.Settings.PromptLog = log
                End If

                ' 2) Build editable body (preserve multi-line entries; separate by a clear separator)
                Dim body As New StringBuilder()
                For i As Integer = 0 To log.Count - 1
                    If i > 0 Then
                        body.AppendLine()
                        body.AppendLine(SepLine)
                        body.AppendLine()
                    End If
                    body.Append(log(i))
                Next

                ' 3) Show editor; if user cancels, ShowCustomWindow should return Nothing
                Dim intro As String = $"Prompt Log (most recent first). Edit entries freely. Keep the line '{SepLine}' between items."
                Dim finalRemark As String = $"OK saves changes (at least one entry must exist). Cancel aborts. Limit is {MaxItems} items (older ones are dropped)."
                Dim result As String = ShowCustomWindow(intro, body.ToString(), finalRemark, AN, NoRTF:=True, Getfocus:=True)

                If result Is Nothing OrElse result = "" Then
                    Exit Sub ' canceled
                End If

                ' 4) Parse back using the separator (preserve internal newlines in each entry)
                Dim parts = result.Split(New String() {vbCrLf & SepLine & vbCrLf}, StringSplitOptions.None)

                Dim updated = New System.Collections.Specialized.StringCollection()
                For Each part In parts
                    Dim trimmed = part.Trim()
                    If trimmed.Length > 0 Then
                        updated.Add(trimmed)
                    End If
                Next

                ' 5) Enforce LIFO cap (keep first MaxItems; they’re most recent-first)
                While updated.Count > MaxItems
                    updated.RemoveAt(updated.Count - 1)
                End While

                ' 6) Save
                My.Settings.PromptLog = updated
                My.Settings.Save()

            Catch
                ' swallow to avoid UI disruption
            End Try
        End Sub

        ''' <summary>
        ''' Logs prompt text to settings and extracts token usage metrics from the JSON response using <paramref name="tokenCountString"/>.
        ''' </summary>
        ''' <param name="root">Parsed JSON response token used for SelectToken reads.</param>
        ''' <param name="tokenCountString">
        ''' Semicolon-separated list of token usage segment names, optionally extended with a numeric multiplier and currency code.
        ''' </param>
        ''' <param name="prompt">Prompt/instruction text recorded in the prompt log and in the cost log (when configured).</param>
        Private Shared Sub LogTokenSpending(ByRef root As JToken, tokenCountString As String, prompt As String)

            ' 0) only run if there's something to log

            If String.IsNullOrWhiteSpace(prompt) Then
                Return
            End If

            ' A) Log latest prompt in My.Settings (LIFO, keep last 25)
            Try
                Dim log = My.Settings.PromptLog
                If log Is Nothing Then
                    log = New System.Collections.Specialized.StringCollection()
                    My.Settings.PromptLog = log
                End If

                Dim ts = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)
                log.Insert(0, $"{ts} | {prompt}")

                While log.Count > PromptLogCap
                    log.RemoveAt(log.Count - 1)
                End While

                My.Settings.Save()
            Catch
                ' ignore settings errors
            End Try

            If String.IsNullOrWhiteSpace(tokenCountString) Then
                Return
            End If

            ' 1) split & trim all parts
            Dim parts() As String
            Try
                parts = tokenCountString _
            .Split(";"c) _
            .Select(Function(p) p.Trim()) _
            .ToArray()
            Catch
                Return
            End Try

            ' 2) determine which parts are segment names vs multiplier & currency
            Dim segmentNames As String()
            Dim multiplier As Double? = Nothing
            Dim currencyCode As String = String.Empty

            If parts.Length >= 3 Then
                segmentNames = parts.Take(parts.Length - 2).ToArray()

                Dim rawMult = parts(parts.Length - 2)
                Dim parsedMult As Double = 0
                If Double.TryParse(rawMult, NumberStyles.Float, CultureInfo.InvariantCulture, parsedMult) Then
                    multiplier = parsedMult
                    currencyCode = parts(parts.Length - 1)
                Else
                    ' invalid multiplier → skip cost line
                    multiplier = Nothing
                End If
            Else
                segmentNames = parts
            End If

            ' 3) extract each token value, auto‑prefix usageMetadata if needed
            Dim segmentValues As New Dictionary(Of String, Long)()
            Dim totalTokens As Long = 0

            For Each name In segmentNames
                Dim path = If(name.Contains("."), name, $"usageMetadata.{name}")
                Dim tok As String = Nothing

                Try
                    tok = root.SelectToken(path)?.ToString()
                Catch
                    Return  ' silent exit on any JSON path error
                End Try

                If String.IsNullOrEmpty(tok) Then
                    Return
                End If

                Dim n As Long = 0
                If Not Long.TryParse(tok, n) Then
                    Return
                End If

                segmentValues(name) = n
                totalTokens += n
            Next

            ' 4) build the log entry
            Dim nowStamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)
            Dim sb As New StringBuilder()
            sb.AppendLine(nowStamp)

            ' truncate prompt + ellipsis if needed
            Dim promptText = prompt
            If promptText.Length > 2048 Then
                promptText = promptText.Substring(0, 2048) & "…"
            End If
            sb.AppendLine("Prompt: " & promptText)

            sb.Append("Token counts: ")
            For Each kvp In segmentValues
                sb.Append($"{kvp.Value} ({kvp.Key}), ")
            Next
            If sb.Length >= 2 Then sb.Length -= 2  ' remove trailing comma+space
            sb.AppendLine()

            sb.AppendLine($"Total tokens: {totalTokens} (total)")

            If multiplier.HasValue Then
                Dim costValue = Math.Round(totalTokens * multiplier.Value / 1000, 2)
                sb.AppendLine($"Value: {currencyCode} {costValue} ({currencyCode} {multiplier.Value}/1000 tokens)")
            End If

            sb.AppendLine()  ' blank line separator            
            Dim entryText = sb.ToString()

            ' 5) determine file path on Desktop
            Dim desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
            Dim filePath = Path.Combine(desktop, "redink-cost.txt")

            ' 6) write with exclusive lock & retry
            Const maxRetries As Integer = 5
            Const delayMs As Integer = 100
            Dim written As Boolean = False

            For attempt As Integer = 1 To maxRetries
                Try
                    Using fs As New FileStream(filePath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None)
                        ' write header if file is new
                        If fs.Length = 0 Then
                            Dim header = $"RED INK FREESTYLE TOKEN SPENDING LOG (USER: {Environment.UserName})" & Environment.NewLine & Environment.NewLine
                            Dim hb() = Encoding.UTF8.GetBytes(header)
                            fs.Write(hb, 0, hb.Length)
                        End If

                        ' append entry
                        fs.Seek(0, SeekOrigin.End)
                        Dim eb() = Encoding.UTF8.GetBytes(entryText)
                        fs.Write(eb, 0, eb.Length)
                        fs.Flush()
                    End Using

                    written = True
                    Exit For

                Catch
                    ' wait a bit then retry
                    Thread.Sleep(delayMs)
                End Try
            Next

            ' 7) if all attempts fail, show error dialog
            If Not written Then
                Debug.WriteLine(
            $"Error writing log file '{filePath}'. " &
            $"Entry was:{Environment.NewLine}{entryText}"
        )
            End If
        End Sub

        ''' <summary>
        ''' Extracts response content from a JSON object using the configured response key/template and handles error payloads.
        ''' </summary>
        ''' <param name="jsonObject">Parsed JSON object returned by the endpoint.</param>
        ''' <param name="ResponseKey">Response key/template used by <c>JsonTemplateFormatter</c> or the literal string "JSON".</param>
        ''' <param name="ResponseText">Original response text used for error messages and "JSON" passthrough.</param>
        ''' <param name="RKMode">Response extraction mode passed through to <c>JsonTemplateFormatter</c>.</param>
        ''' <param name="DetectToolCall">Regex pattern for tool call detection.</param>
        ''' <param name="binaryOutputDirectory">Optional directory where binary outputs (images) are saved instead of the Desktop.</param>
        ''' <returns>Extracted response text; empty string on handled error.</returns>
        Private Shared Function HandleObject(jsonObject As Newtonsoft.Json.Linq.JObject, ResponseKey As String, ResponseText As String, RKMode As Integer, DetectToolCall As String, Optional binaryOutputDirectory As String = Nothing, Optional Hidesplash As Boolean = False, Optional propagateFailure As System.Boolean = False) As String

            ' Extract the "error" segment
            Dim text As String = FindJsonProperty(jsonObject, "error")

            If Not String.IsNullOrEmpty(text) Then
                text = FindJsonProperty(jsonObject, "message")
                If propagateFailure Then Throw New System.IO.IOException("The model service rejected the request. " & Left(If(text, ""), 256))
                If Not Hidesplash Then
                    ShowCustomMessageBox($"The LLM API generated the following error message: {Environment.NewLine}{text}{Environment.NewLine}{ResponseText}")
                End If
                Return ""
            Else

                text = ""

                Dim ImageFile As String = ImageDecoder.DecodeAndSaveImage(jsonObject, binaryOutputDirectory)
                If Not String.IsNullOrWhiteSpace(ImageFile) Then
                    text = vbCrLf & "Image saved to: " & ImageFile & vbCrLf
                    text = text.Replace("\", "\\")
                End If

                If ResponseKey = "JSON" OrElse
                  (Not String.IsNullOrWhiteSpace(DetectToolCall) AndAlso
                   Regex.IsMatch(ResponseText, DetectToolCall, RegexOptions.Singleline Or RegexOptions.CultureInvariant)) Then

                    text = ResponseText
                Else
                    Dim hasLoop = Regex.IsMatch(ResponseKey, "\{\%\s*for\s+([^\s\%]+)\s*\%\}", RegexOptions.Singleline)
                    Dim hasPh = Regex.IsMatch(ResponseKey, "\{([^}]+)\}")
                    If Not hasLoop AndAlso Not hasPh Then
                        ' Citation adapters separate evidence from answer content on a clone.
                        ' Preserve the original response and the formatter's lossless fragments.
                        JsonTemplateFormatter.NormalizeSources(jsonObject)
                        Dim answerPayload As Newtonsoft.Json.Linq.JObject = Nothing
                        Dim citations As System.String = ExtractCitations(jsonObject, answerPayload)
                        text &= JsonTemplateFormatter.FormatJsonWithTemplate(answerPayload, ResponseKey, RKMode) & citations
                    Else
                        ' Explicit templates retain full access to metadata and source links.
                        text &= JsonTemplateFormatter.FormatJsonWithTemplate(jsonObject, ResponseKey, RKMode)
                    End If
                End If

                Return text
            End If
        End Function

        ''' <summary>
        ''' Removes selected Unicode control/format/separator characters from <paramref name="text"/> while preserving spaces and CR/LF.
        ''' </summary>
        ''' <param name="text">Input text.</param>
        ''' <returns>Text with hidden marker categories removed.</returns>
        ''' <exception cref="System.Exception">Thrown when <paramref name="text"/> is <c>Nothing</c>.</exception>
        Public Shared Function RemoveHiddenMarkers(text As String) As String
            If text Is Nothing Then
                Throw New System.Exception("Cannot remove hidden markers from a null string.")
            End If

            Dim sb As New StringBuilder(text.Length)
            For Each ch As Char In text
                Dim uc As UnicodeCategory = Char.GetUnicodeCategory(ch)

                ' Allow ordinary space plus CR (U+000D) and LF (U+000A).
                If ch = " "c OrElse
                   ch = ChrW(13) OrElse      ' Carriage Return
                   ch = ChrW(10) OrElse      ' Line Feed
                   (uc <> UnicodeCategory.Control AndAlso
                    uc <> UnicodeCategory.Format AndAlso
                    uc <> UnicodeCategory.LineSeparator AndAlso
                    uc <> UnicodeCategory.ParagraphSeparator AndAlso
                    uc <> UnicodeCategory.SpaceSeparator) Then

                    sb.Append(ch)
                End If
            Next

            Return sb.ToString()
        End Function

        ''' <summary>
        ''' Extracts citations/references from known JSON response shapes and formats them into a human-readable list.
        ''' </summary>
        ''' <param name="jsonObj">JSON object to inspect.</param>
        ''' <returns>Formatted citations text; returns an empty string if no citations are found.</returns>
        Public Shared Function ExtractCitations(ByRef jsonObj As JObject, Optional ByRef answerPayload As Newtonsoft.Json.Linq.JObject = Nothing) As String
            answerPayload = DirectCast(jsonObj.DeepClone(), Newtonsoft.Json.Linq.JObject)
            Try
                Dim OriginalJsonObj As JObject = CType(jsonObj.DeepClone(), JObject)
                Dim citationList As New List(Of String)
                Dim sourceUris As New HashSet(Of String)

                ' 1. Attempt extraction from candidates path (if present)
                Dim candidateCitations As JToken = jsonObj.SelectToken("candidates[0].content.parts[0].citations")
                If candidateCitations IsNot Nothing Then
                    If candidateCitations.Type = JTokenType.Array Then
                        For Each citation As JObject In candidateCitations
                            ProcessCitationObject(citation, citationList, sourceUris)
                        Next
                    ElseIf candidateCitations.Type = JTokenType.Object Then
                        ProcessCitationObject(CType(candidateCitations, JObject), citationList, sourceUris)
                    End If
                End If

                ' 2. Check for top-level citations (outside of candidates)
                Dim topLevelCitations As JToken = jsonObj.SelectToken("citations")
                If topLevelCitations IsNot Nothing Then
                    If topLevelCitations.Type = JTokenType.Array Then
                        For Each citation As JToken In topLevelCitations
                            If citation.Type = JTokenType.String Then
                                citationList.Add(citation.ToString())
                            ElseIf citation.Type = JTokenType.Object Then
                                ProcessCitationObject(CType(citation, JObject), citationList, sourceUris)
                            End If
                        Next
                    ElseIf topLevelCitations.Type = JTokenType.Object Then
                        ' Handle Format 2 (fullNote/shortNote) in a top-level object
                        Dim fullNote As String = topLevelCitations("fullNote")?.ToString()
                        If Not String.IsNullOrEmpty(fullNote) Then
                            citationList.Add(fullNote)
                        End If
                        Dim shortNote As String = topLevelCitations("shortNote")?.ToString()
                        If Not String.IsNullOrEmpty(shortNote) Then
                            citationList.Add(shortNote)
                        End If
                        ' In case no fullNote exists, fallback to checking for a URL
                        Dim url As String = topLevelCitations("url")?.ToString()
                        If Not String.IsNullOrEmpty(url) Then
                            citationList.Add(url)
                        End If
                    End If
                End If

                ' 3. Check citation metadata sources
                Dim metadataSources As JToken = jsonObj.SelectToken("citationMetadata.citationSources")
                If metadataSources IsNot Nothing AndAlso metadataSources.Type = JTokenType.Array Then
                    For Each source As JObject In metadataSources
                        ProcessMetadataSource(source, citationList, sourceUris)
                    Next
                End If

                ' 3b. Evaluate Google grounding supports.
                ProcessGroundingSupports(jsonObj, citationList, sourceUris, answerPayload)

                ' 4. Check legacy formats
                ExtractLegacyCitations(jsonObj, citationList, sourceUris)

                Debug.WriteLine("Total citations count: " & citationList.Count.ToString())

                ' 5. Build output: if any citation was found, format them; otherwise fall back.
                If citationList.Count > 0 Then
                    Debug.WriteLine("Citations: " & String.Join(", ", citationList))
                    Return FormatCitations(citationList)
                Else
                    Dim result As String = ExtractSimpleCitations(OriginalJsonObj)
                    Debug.WriteLine("Fallback Result = " & result)
                    Return result
                End If

            Catch ex As Exception
                Debug.WriteLine("Error parsing citations: " & ex.Message)
            End Try

            Return String.Empty
        End Function

        ''' <summary>
        ''' Interprets a citation object and appends extracted citation text/URLs to the output lists.
        ''' </summary>
        ''' <param name="citation">Citation object.</param>
        ''' <param name="citationList">List that receives formatted citation entries.</param>
        ''' <param name="sourceUris">Set used to deduplicate source URLs.</param>
        Private Shared Sub ProcessCitationObject(citation As JObject, ByRef citationList As List(Of String), ByRef sourceUris As HashSet(Of String))
            Try
                ' Format 1: Check for a "source" property (MLA/Chicago style)
                Dim source = citation.SelectToken("source")
                If source IsNot Nothing Then
                    AddSource(source, citationList, sourceUris)
                    ' Optionally include an inline citation if available
                    Dim inlineCitation = citation("inlineCitation")?.ToString()
                    If Not String.IsNullOrEmpty(inlineCitation) Then
                        citationList.Add("Inline: " & inlineCitation)
                    End If
                    Return
                End If

                ' Format 2: Check for a "fullNote" property (full note/short note format)
                Dim fullNote As String = citation("fullNote")?.ToString()
                If Not String.IsNullOrEmpty(fullNote) Then
                    citationList.Add(fullNote)
                    Return
                End If

                ' Format 3: IEEE style with "referenceEntry"
                Dim refEntry As String = citation("referenceEntry")?.ToString()
                If Not String.IsNullOrEmpty(refEntry) Then
                    Dim ieeeUri As String = ExtractIeeeUri(refEntry)
                    If Not String.IsNullOrEmpty(ieeeUri) AndAlso sourceUris.Add(ieeeUri) Then
                        citationList.Add($"{refEntry} | Source: {ieeeUri}")
                    Else
                        citationList.Add(refEntry)
                    End If
                    Return
                End If

                ' Format 4: Harvard style with "referenceList.entry" and optionally "textualCitation"
                Dim refListToken As JToken = citation.SelectToken("referenceList.entry")
                If refListToken IsNot Nothing Then
                    Dim refList As String = refListToken.ToString()
                    Dim harvardUri As String = ExtractHarvardUri(refList)
                    Dim textualCitation As String = citation("textualCitation")?.ToString()
                    Dim formattedCitation As String = (If(Not String.IsNullOrEmpty(textualCitation), textualCitation, "") & " | " & refList).Trim(" "c, "|"c)
                    citationList.Add(formattedCitation)
                    Return
                End If

                ' Fallback: If the citation object has a "url" property directly, extract it.
                Dim url As String = citation("url")?.ToString()
                If Not String.IsNullOrEmpty(url) AndAlso sourceUris.Add(url) Then
                    citationList.Add(url)
                End If

            Catch ex As Exception
                Debug.WriteLine("Error processing citation object: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Extracts citation metadata from a <c>citationSources</c> entry and appends a formatted line to <paramref name="citationList"/>.
        ''' </summary>
        ''' <param name="source">Citation source JSON object.</param>
        ''' <param name="citationList">List that receives formatted citation entries.</param>
        ''' <param name="sourceUris">Set used to deduplicate source URLs.</param>
        Private Shared Sub ProcessMetadataSource(source As JObject, ByRef citationList As List(Of String), ByRef sourceUris As HashSet(Of String))
            Try
                Dim uri As String = source("uri")?.ToString()
                If Not String.IsNullOrEmpty(uri) AndAlso sourceUris.Add(uri) Then
                    Dim title As String = source("title")?.ToString()
                    If String.IsNullOrWhiteSpace(title) Then title = "No title"
                    Dim authors As String = String.Join(", ", source.SelectTokens("authors[*].given").Select(Function(t) t.ToString()))
                    Dim doi As String = source("doi")?.ToString()
                    citationList.Add($"Source: {title} | Authors: {If(authors, "Unknown")} | DOI: {If(doi, "N/A")} | URL: {uri}")
                End If
            Catch ex As Exception
                Debug.WriteLine("Error processing metadata source: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Extracts and formats citation details from a <c>source</c> token and appends it to <paramref name="citationList"/>.
        ''' </summary>
        ''' <param name="source">Source token containing citation details.</param>
        ''' <param name="citationList">List that receives formatted citation entries.</param>
        ''' <param name="sourceUris">Set used to deduplicate source URLs.</param>
        Private Shared Sub AddSource(source As JToken, ByRef citationList As List(Of String), ByRef sourceUris As HashSet(Of String))
            Try
                Dim uri As String = source("uri")?.ToString()
                If String.IsNullOrEmpty(uri) OrElse sourceUris.Contains(uri) Then Return

                Dim sb As New StringBuilder()
                sb.Append("Source: ")

                ' Build title with container if available
                Dim title As String = source("title")?.ToString()
                Dim container As String = source("containerTitle")?.ToString()
                If Not String.IsNullOrEmpty(container) Then
                    sb.Append($"{title}. In: {container}")
                Else
                    sb.Append(title)
                End If

                ' Add authors
                Dim authors = source.SelectTokens("authors[*]")
                If authors IsNot Nothing AndAlso authors.Any() Then
                    sb.Append(" | Authors: ")
                    For Each author In authors
                        Dim given As String = author("given")?.ToString()
                        Dim family As String = author("family")?.ToString()
                        If Not String.IsNullOrEmpty(family) Then
                            sb.Append($"{family}, {given}; ")
                        End If
                    Next
                    If sb.Length > 2 Then
                        sb.Length -= 2 ' Remove last semicolon and space
                    End If
                End If

                ' Add publication info
                Dim pubDate As String = source("publicationDate")?.ToString()
                If Not String.IsNullOrEmpty(pubDate) Then
                    sb.Append($" | Published: {pubDate}")
                End If

                ' Add DOI if available
                Dim doi As String = source("doi")?.ToString()
                If Not String.IsNullOrEmpty(doi) Then
                    sb.Append($" | DOI: {doi}")
                End If
                sb.Append($" | URL: {uri}")

                citationList.Add(sb.ToString())
                sourceUris.Add(uri)
            Catch ex As Exception
                Debug.WriteLine("Error adding source: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Extracts legacy citation URLs from older JSON response shapes.
        ''' </summary>
        ''' <param name="jsonObj">JSON object to inspect.</param>
        ''' <param name="citationList">List that receives formatted citation entries.</param>
        ''' <param name="sourceUris">Set used to deduplicate source URLs.</param>
        Private Shared Sub ExtractLegacyCitations(jsonObj As JObject, ByRef citationList As List(Of String), ByRef sourceUris As HashSet(Of String))
            Try
                ' Old format v0.9 compatibility: look for any "sources" with a URL.
                Dim legacyCitations = jsonObj.SelectTokens("$..sources[?(@.url)]")
                For Each legacySource In legacyCitations
                    Dim url As String = legacySource("url")?.ToString()
                    If Not String.IsNullOrEmpty(url) AndAlso sourceUris.Add(url) Then
                        citationList.Add($"Legacy source: {url}")
                    End If
                Next
            Catch ex As Exception
                Debug.WriteLine("Error processing legacy citations: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Extracts a DOI from an IEEE reference entry and returns a DOI URL when present.
        ''' </summary>
        ''' <param name="refEntry">Reference entry string.</param>
        ''' <returns>DOI URL when detected; otherwise an empty string.</returns>
        Private Shared Function ExtractIeeeUri(refEntry As String) As String
            Try
                Dim doiMatch = Regex.Match(refEntry, "doi:\s*(\S+)")
                If doiMatch.Success Then
                    ' Trim any trailing punctuation
                    Return $"https://doi.org/{doiMatch.Groups(1).Value.TrimEnd("."c)}"
                End If
            Catch ex As Exception
                Debug.WriteLine("DOI extraction error: " & ex.Message)
            End Try
            Return String.Empty
        End Function

        ''' <summary>
        ''' Extracts a URL from a Harvard-style reference entry when it contains an "Available at:" segment.
        ''' </summary>
        ''' <param name="refEntry">Reference entry string.</param>
        ''' <returns>Extracted URL when detected; otherwise an empty string.</returns>
        Private Shared Function ExtractHarvardUri(refEntry As String) As String
            Try
                Dim uriMatch = Regex.Match(refEntry, "Available at:\s*(\S+)\s*\(")
                If uriMatch.Success Then
                    Return uriMatch.Groups(1).Value
                End If
            Catch ex As Exception
                Debug.WriteLine("Harvard URI extraction error: " & ex.Message)
            End Try
            Return String.Empty
        End Function

        ''' <summary>
        ''' Formats a list of citation strings into a numbered "References:" section and wraps URLs as Markdown links.
        ''' </summary>
        ''' <param name="citationList">List of citations to format.</param>
        ''' <returns>Formatted citations section.</returns>
        Private Shared Function FormatCitations(citationList As List(Of String)) As String
            Dim sb As New StringBuilder()
            sb.AppendLine()
            sb.AppendLine()
            sb.AppendLine(vbCrLf & vbCrLf & "References:")
            For i As Integer = 0 To citationList.Count - 1
                Dim text As String = System.Text.RegularExpressions.Regex.Replace(
                                        citationList(i),
                                        "(?<!\]\()https?://\S+",
                                        Function(m) $"[{m.Value}]({m.Value})")
                sb.AppendLine($"[{i + 1}] {text}")
            Next
            Return sb.ToString()
        End Function

        ''' <summary>
        ''' Extracts citations from the simple <c>citations</c> JSON property and formats them as a numbered list.
        ''' </summary>
        ''' <param name="jsonObj">JSON object passed by reference.</param>
        ''' <returns>Formatted citation output; empty string on parse errors or if no citations are present.</returns>
        Private Shared Function ExtractSimpleCitations(ByRef jsonObj As JObject) As String
            Try
                Dim citations As JToken = jsonObj.SelectToken("citations")
                Dim citationList As New List(Of String)

                If citations IsNot Nothing Then
                    If citations.Type = JTokenType.Array Then
                        For Each citation As JToken In citations
                            If citation.Type = JTokenType.String Then
                                citationList.Add(citation.ToString())
                            ElseIf citation.Type = JTokenType.Object Then
                                Dim url As JToken = citation.SelectToken("url")
                                If url IsNot Nothing Then
                                    citationList.Add(url.ToString())
                                Else
                                    Dim fullNote As String = citation("fullNote")?.ToString()
                                    If Not String.IsNullOrEmpty(fullNote) Then
                                        citationList.Add(fullNote)
                                    End If
                                End If
                            End If
                        Next
                    ElseIf citations.Type = JTokenType.Object Then
                        Dim fullNote As String = citations("fullNote")?.ToString()
                        If Not String.IsNullOrEmpty(fullNote) Then
                            citationList.Add(fullNote)
                        Else
                            Dim url As String = citations("url")?.ToString()
                            If Not String.IsNullOrEmpty(url) Then
                                citationList.Add(url)
                            End If
                        End If
                    End If
                End If

                Dim simpleCitationOutput As New StringBuilder()
                simpleCitationOutput.AppendLine(vbCrLf)
                For i As Integer = 0 To citationList.Count - 1
                    simpleCitationOutput.AppendLine("[" & (i + 1).ToString() & "] " & citationList(i))
                Next

                Return simpleCitationOutput.ToString()

            Catch ex As Exception
                Debug.WriteLine("Error parsing JSON for simple citations: " & ex.Message)
            End Try

            Return String.Empty
        End Function

        ''' <summary>
        ''' Extracts and formats citations from Google grounding metadata (<c>groundingSupports</c>/<c>groundingChunks</c>).
        ''' </summary>
        ''' <param name="jsonObj">JSON response object.</param>
        ''' <param name="citationList">List that receives formatted citation entries.</param>
        ''' <param name="sourceUris">Set used to deduplicate source URLs.</param>
        Private Shared Sub ProcessGroundingSupports(jsonObj As Newtonsoft.Json.Linq.JObject,
                                            ByRef citationList As System.Collections.Generic.List(Of String),
                                            ByRef sourceUris As System.Collections.Generic.HashSet(Of String),
                                            Optional answerPayload As Newtonsoft.Json.Linq.JObject = Nothing)

            ' This adapter owns the grounding schema. Evidence segments repeat answer text;
            ' they are not additional answer fragments. Remove only their metadata container
            ' from the text projection, never from the original used to render references.
            If answerPayload IsNot Nothing Then
                For Each metadata As Newtonsoft.Json.Linq.JToken In answerPayload.SelectTokens("candidates[*].groundingMetadata").ToList()
                    Dim propertyNode As Newtonsoft.Json.Linq.JProperty = TryCast(metadata.Parent, Newtonsoft.Json.Linq.JProperty)
                    If propertyNode IsNot Nothing Then propertyNode.Remove()
                Next
            End If

            Try
                ' Check expected paths.
                Dim supports As Newtonsoft.Json.Linq.JToken =
            jsonObj.SelectToken("candidates[0].groundingMetadata.groundingSupports")
                Dim chunks As Newtonsoft.Json.Linq.JToken =
            jsonObj.SelectToken("candidates[0].groundingMetadata.groundingChunks")

                If supports Is Nothing OrElse chunks Is Nothing _
           OrElse supports.Type <> Newtonsoft.Json.Linq.JTokenType.Array _
           OrElse chunks.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then Exit Sub

                ' Process each support segment.
                For Each support As Newtonsoft.Json.Linq.JObject In supports

                    Dim segText As String = support.SelectToken("segment.text")?.ToString()
                    Dim idxTokens As Newtonsoft.Json.Linq.JToken =
                support.SelectToken("groundingChunkIndices")

                    If System.String.IsNullOrWhiteSpace(segText) _
               OrElse idxTokens Is Nothing _
               OrElse idxTokens.Type <> Newtonsoft.Json.Linq.JTokenType.Array Then Continue For

                    segText = RemoveMarkdownFormatting(segText)
                    Dim sb As New System.Text.StringBuilder()
                    sb.Append("... " &
                      segText.Replace(vbCrLf, " ") _
                             .Replace(vbCr, " ") _
                             .Replace(vbLf, " ") _
                             .Trim() &
                      " ...")

                    ' Segment-level deduplication.
                    Dim localUris As New System.Collections.Generic.HashSet(Of String)(
                                    System.StringComparer.OrdinalIgnoreCase)

                    For Each idxTok In idxTokens
                        Dim idx As Integer
                        If Not Integer.TryParse(idxTok.ToString(), idx) Then Continue For
                        If idx < 0 OrElse idx >= chunks.Count Then Continue For

                        Dim webObj As Newtonsoft.Json.Linq.JObject = TryCast(chunks(idx).SelectToken("web"), JObject)
                        If webObj Is Nothing Then Continue For

                        Dim uri As String = webObj("uri")?.ToString()
                        Dim title As String = webObj("title")?.ToString()

                        If System.String.IsNullOrWhiteSpace(uri) _
                   OrElse Not localUris.Add(uri) Then Continue For

                        If System.String.IsNullOrWhiteSpace(title) Then title = "No title"

                        sb.Append(" ([" & title & "](" & uri & "))")
                    Next

                    citationList.Add(sb.ToString())
                Next

            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("Error processing groundingSupports: " & ex.Message)
            End Try
        End Sub

        ' Keep routing and the transport on the same MIME contract. An exact filter takes
        ' precedence over the first unfiltered variant, including its legacy malformed-filter fallback.
        Private Shared Function ResolveBinaryObjectCall(variants As System.String, mime As System.String) As System.String
            Dim fallback As System.String = Nothing
            For Each raw In If(variants, System.String.Empty).Split("¦"c)
                Dim entry = raw.Trim()
                If entry.Length = 0 Then Continue For
                Dim closeBracket = If(entry.StartsWith("[", System.StringComparison.Ordinal), entry.IndexOf("]"c), -1)
                If closeBracket <= 0 Then
                    If fallback Is Nothing Then fallback = entry
                Else
                    For Each allowed In entry.Substring(1, closeBracket - 1).Split(","c)
                        If System.String.Equals(FixMimeType(allowed.Trim()), mime, System.StringComparison.OrdinalIgnoreCase) Then
                            Return entry.Substring(closeBracket + 1).TrimStart()
                        End If
                    Next
                End If
            Next
            Return fallback
        End Function

        ''' <summary>
        ''' Returns a standards-compliant MIME type for a given (possibly legacy or vendor-prefixed) MIME type.
        ''' </summary>
        ''' <param name="legacyType">The input MIME type (may be legacy, nonstandard, or correct).</param>
        ''' <returns>The corrected, standard MIME type (or original if not matched).</returns>
        Public Shared Function FixMimeType(legacyType As String) As String
            If String.IsNullOrWhiteSpace(legacyType) Then Return "application/octet-stream"
            Select Case legacyType.Trim.ToLowerInvariant()
                ' --- Images ---
                Case "image/x-png", "image/x-citrix-png" : Return "image/png"
                Case "image/x-jpeg", "image/pjpeg", "image/pjepg", "image/x-pjpeg", "image/x-citrix-jpeg" : Return "image/jpeg"
                Case "image/jpg" : Return "image/jpeg"
                Case "image/x-bmp", "image/x-ms-bmp" : Return "image/bmp"
                Case "image/x-tiff" : Return "image/tiff"
                Case "image/x-emf" : Return "image/emf"
                Case "image/x-wmf" : Return "image/wmf"
                Case "image/x-icon" : Return "image/vnd.microsoft.icon"
                Case "image/ico" : Return "image/vnd.microsoft.icon"
                Case "image/svg" : Return "image/svg+xml"
                Case "image/x-svg" : Return "image/svg+xml"
                ' --- Audio/Video ---
                Case "audio/x-wav" : Return "audio/wav"
                Case "audio/x-mp3", "audio/mpeg3" : Return "audio/mpeg"
                Case "audio/x-midi", "audio/midi" : Return "audio/midi"
                Case "video/x-msvideo" : Return "video/x-msvideo"
                ' --- Documents ---
                Case "application/x-pdf", "application/pdfx" : Return "application/pdf"
                Case "application/x-rtf" : Return "application/rtf"
                Case "application/x-msword" : Return "application/msword"
                Case "application/x-msexcel" : Return "application/vnd.ms-excel"
                Case "application/x-mspowerpoint" : Return "application/vnd.ms-powerpoint"
                Case "application/vnd.ms-word.document.macroenabled.12" : Return "application/msword"
                Case "application/vnd.ms-excel.sheet.macroenabled.12" : Return "application/vnd.ms-excel"
                Case "application/vnd.ms-powerpoint.presentation.macroenabled.12" : Return "application/vnd.ms-powerpoint"
                ' --- Office Open XML ---
                Case "application/x-docx" : Return "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                Case "application/x-xlsx" : Return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                Case "application/x-pptx" : Return "application/vnd.openxmlformats-officedocument.presentationml.presentation"
                ' --- Archives/Compression ---
                Case "application/x-zip-compressed", "application/x-zip" : Return "application/zip"
                Case "application/x-gzip" : Return "application/gzip"
                Case "application/x-tar" : Return "application/x-tar"
                Case "application/x-7z-compressed" : Return "application/x-7z-compressed"
                ' --- Text/CSV ---
                Case "text/x-csv" : Return "text/csv"
                Case "text/x-log" : Return "text/plain"
                Case "text/x-ini" : Return "text/plain"
                ' --- Misc ---
                Case "application/x-shockwave-flash" : Return "application/vnd.adobe.flash.movie"
                Case "application/x-msdownload" : Return "application/octet-stream"
                Case "application/x-bittorrent" : Return "application/x-bittorrent"
                Case "application/x-iso9660-image" : Return "application/x-iso9660-image"
                ' --- Defaults and unknowns ---
                Case "" : Return "application/octet-stream"
                Case Else
                    ' Special handling for some popular typos and aliases:
                    If legacyType.ToLowerInvariant() = "image/jpg" Then Return "image/jpeg"
                    If legacyType.ToLowerInvariant() = "image/tif" Then Return "image/tiff"
                    Return legacyType
            End Select
        End Function

        ''' <summary>
        ''' Recursively searches a JSON token for a property name and returns its first string value.
        ''' </summary>
        ''' <param name="token">Token to search.</param>
        ''' <param name="searchtext">Property name to match.</param>
        ''' <returns>Property value as string when found; otherwise <c>Nothing</c>.</returns>
        Public Shared Function FindJsonProperty(token As JToken, searchtext As String) As String
            If token.Type = JTokenType.Object Then
                For Each prop As JProperty In CType(token, JObject).Properties()
                    If prop.Name = searchtext Then
                        Return prop.Value.ToString()
                    End If
                    Dim result As String = FindJsonProperty(prop.Value, searchtext)
                    If Not String.IsNullOrEmpty(result) Then Return result
                Next
            ElseIf token.Type = JTokenType.Array Then
                For Each item As JToken In CType(token, JArray)
                    Dim result As String = FindJsonProperty(item, searchtext)
                    If Not String.IsNullOrEmpty(result) Then Return result
                Next
            End If
            Return Nothing
        End Function

        ''' <summary>
        ''' Ensures an OAuth2 access token is available and not expired, refreshing it when needed via <c>GoogleOAuthHelper</c>.
        ''' </summary>
        ''' <param name="context">Shared configuration context where decoded API keys and expiry timestamps are stored.</param>
        ''' <param name="clientEmail">OAuth2 client email passed to <c>GoogleOAuthHelper</c>.</param>
        ''' <param name="ClientScopes">OAuth2 scopes passed to <c>GoogleOAuthHelper</c>.</param>
        ''' <param name="PrivateKey">Private key string used to construct a PEM key for <c>GoogleOAuthHelper</c>.</param>
        ''' <param name="AuthServer">Token endpoint URI passed to <c>GoogleOAuthHelper</c>.</param>
        ''' <param name="TLife">Lifetime in seconds used to compute expiry timestamps in <paramref name="context"/>.</param>
        ''' <param name="SecondAPI">If <c>True</c>, updates the secondary token fields in <paramref name="context"/>.</param>
        ''' <returns>Access token string; returns an empty string on errors.</returns>
        Public Shared Async Function GetFreshAccessToken(context As ISharedContext, ByVal clientEmail As String, ByVal ClientScopes As String, ByVal PrivateKey As String, ByVal AuthServer As String, ByVal TLife As Long, ByVal SecondAPI As Boolean, Optional ByVal silent As Boolean = False, Optional ByVal forceRefresh As Boolean = False, Optional cancellationToken As System.Threading.CancellationToken = Nothing, Optional mcpEndpoint As System.String = "", Optional rejectedMcpToken As System.String = "") As System.Threading.Tasks.Task(Of String)
            cancellationToken.ThrowIfCancellationRequested()
            silent = silent OrElse IsHeadlessExecution
            If IsAutomaticMCPOAuth(AuthServer) Then
                Dim resourceEndpoint As System.String = mcpEndpoint
                If System.String.IsNullOrWhiteSpace(resourceEndpoint) Then resourceEndpoint = If(SecondAPI, context.INI_Endpoint_2, context.INI_Endpoint)
                Dim authorization As MCPProtectedResourceOAuthResult = Await GetAutomaticMCPAuthorizationAsync(
                    resourceEndpoint, ClientScopes, forceRefresh, rejectedMcpToken, silent, cancellationToken).ConfigureAwait(False)
                Return authorization.AccessToken
            End If
            Try

                Dim accessToken As String = String.Empty
                Dim currentexpiry As DateTime
                If SecondAPI Then
                    accessToken = context.DecodedAPI_2
                    currentexpiry = context.TokenExpiry_2
                Else
                    accessToken = context.DecodedAPI
                    currentexpiry = context.TokenExpiry
                End If

                If context.INI_APIDebug Then
                    Dim dbg As New StringBuilder()
                    dbg.AppendLine("[OAuth2 Debug] GetFreshAccessToken called")
                    dbg.AppendLine($"  SecondAPI       = {SecondAPI}")
                    dbg.AppendLine($"  clientEmail     = {If(String.IsNullOrWhiteSpace(clientEmail), "(empty)", clientEmail)}")
                    dbg.AppendLine($"  ClientScopes    = {If(String.IsNullOrWhiteSpace(ClientScopes), "(empty)", ClientScopes)}")
                    dbg.AppendLine($"  AuthServer      = {If(String.IsNullOrWhiteSpace(AuthServer), "(empty)", AuthServer)}")
                    dbg.AppendLine($"  TLife           = {TLife}")
                    dbg.AppendLine($"  PrivateKey len  = {If(PrivateKey IsNot Nothing, PrivateKey.Length.ToString(), "Nothing")}")
                    dbg.AppendLine($"  Private key     = {If(System.String.IsNullOrEmpty(PrivateKey), "(empty)", "present")}")
                    dbg.AppendLine($"  Cached token    = {If(System.String.IsNullOrEmpty(accessToken), "(empty)", "present")}")
                    dbg.AppendLine($"  Token expiry    = {currentexpiry:yyyy-MM-dd HH:mm:ss} UTC")
                    dbg.AppendLine($"  UtcNow          = {DateTime.UtcNow:yyyy-MM-dd HH:mm:ss} UTC")
                    dbg.AppendLine($"  Token expired?  = {DateTime.UtcNow >= currentexpiry}")
                    WriteDebugError(dbg.ToString())
                End If

                If Not String.IsNullOrWhiteSpace(AuthServer) AndAlso AuthServer.Contains("¦") Then
                    Dim cacheKey As String = BuildMCPTokenCacheKey(clientEmail, AuthServer)
                    Dim cached As MCPCachedToken = GetCachedMCPToken(cacheKey)

                    If Not forceRefresh AndAlso
                       cached IsNot Nothing AndAlso
                       Not String.IsNullOrEmpty(cached.AccessToken) AndAlso
                       DateTime.UtcNow < cached.ExpiryUtc Then

                        If context.INI_APIDebug Then
                            WriteDebugError("[OAuth2 Debug] Using cached MCP access token from MCP token cache.")
                        End If

                        Return cached.AccessToken
                    End If

                    If context.INI_APIDebug Then
                        WriteDebugError("[OAuth2 Debug] MCP token cache miss, expired, or forced refresh — acquiring fresh token via interactive flow.")
                    End If

                    If IsHeadlessExecution Then RequireInteractiveExecution("model OAuth authorization", "noninteractive_auth_required")
                    If TypeOf context Is IsolatedModelCallContext Then
                        Throw New System.InvalidOperationException("The configured model requires foreground OAuth authorization before an isolated call can use it.")
                    End If
                    SetMCPOAuthDebugEnabled(context.INI_APIDebug)

                    Dim oauthResult As MCPProtectedResourceOAuthResult =
                        Await GetInteractiveMCPAccessTokenAsync(
                            clientEmail,
                            ClientScopes,
                            PrivateKey,
                            AuthServer,
                            silent).ConfigureAwait(False)

                    Dim freshToken As String = If(oauthResult?.AccessToken, "")
                    If String.IsNullOrEmpty(freshToken) Then
                        Return String.Empty
                    End If

                    Dim expiresInSeconds As Integer = If(TLife > 0, CInt(TLife), 3600)
                    If oauthResult IsNot Nothing AndAlso oauthResult.ExpiresIn > 0 Then
                        expiresInSeconds = oauthResult.ExpiresIn
                    End If

                    Dim freshExpiryUtc As DateTime = DateTime.UtcNow.AddSeconds(Math.Max(60, expiresInSeconds - 300))
                    StoreCachedMCPToken(cacheKey, freshToken, freshExpiryUtc)

                    Return freshToken
                End If

                PrivateKey = PrivateKey.Replace("\n", "")

                Dim formattedKey As String = String.Empty

                For i As Integer = 0 To PrivateKey.Length - 1 Step 64
                    If i + 64 <= PrivateKey.Length Then
                        formattedKey &= PrivateKey.Substring(i, 64) & vbLf
                    Else
                        formattedKey &= PrivateKey.Substring(i) & vbLf
                    End If
                Next

                If silent OrElse TypeOf context Is IsolatedModelCallContext Then
                    If forceRefresh OrElse System.String.IsNullOrEmpty(accessToken) OrElse System.DateTime.UtcNow >= currentexpiry Then
                        Dim lifetime As System.Int64 = If(TLife > 0, TLife, 3600)
                        Dim pemKey As System.String = "-----BEGIN PRIVATE KEY-----" & Microsoft.VisualBasic.vbLf & formattedKey & "-----END PRIVATE KEY-----" & Microsoft.VisualBasic.vbLf
                        accessToken = Await GoogleOAuthHelper.GetAccessToken(clientEmail, pemKey, ClientScopes,
                            AuthServer, lifetime, True, cancellationToken).ConfigureAwait(False)
                        If SecondAPI Then
                            context.TokenExpiry_2 = System.DateTime.UtcNow.AddSeconds(System.Math.Max(1, lifetime - 300))
                            context.DecodedAPI_2 = accessToken
                        Else
                            context.TokenExpiry = System.DateTime.UtcNow.AddSeconds(System.Math.Max(1, lifetime - 300))
                            context.DecodedAPI = accessToken
                        End If
                    End If
                    Return accessToken
                End If

                GoogleOAuthHelper.client_email = clientEmail
                GoogleOAuthHelper.private_key = "-----BEGIN PRIVATE KEY-----" & vbLf & formattedKey & "-----END PRIVATE KEY-----" & vbLf
                GoogleOAuthHelper.scopes = ClientScopes
                GoogleOAuthHelper.token_uri = AuthServer
                GoogleOAuthHelper.token_life = If(TLife > 0, TLife, 3600)

                If context.INI_APIDebug Then
                    Dim dbg As New StringBuilder()
                    dbg.AppendLine("[OAuth2 Debug] PEM key prepared")
                    dbg.AppendLine($"  Formatted key length = {GoogleOAuthHelper.private_key.Length}")
                    dbg.AppendLine($"  Starts with BEGIN    = {GoogleOAuthHelper.private_key.StartsWith("-----BEGIN")}")
                    dbg.AppendLine($"  Contains real LF     = {GoogleOAuthHelper.private_key.Contains(vbLf)}")
                    dbg.AppendLine($"  Contains literal \n  = {GoogleOAuthHelper.private_key.Contains("\n")}")
                    dbg.AppendLine($"  token_life           = {GoogleOAuthHelper.token_life}")
                    WriteDebugError(dbg.ToString())
                End If

                If String.IsNullOrEmpty(accessToken) OrElse DateTime.UtcNow >= currentexpiry Then
                    ' Token is missing or expired, fetch a new one.
                    If context.INI_APIDebug Then WriteDebugError("[OAuth2 Debug] Token missing or expired — calling GetAccessToken()...")

                    accessToken = Await GoogleOAuthHelper.GetAccessToken()

                    If context.INI_APIDebug Then
                        WriteDebugError($"[OAuth2 Debug] GetAccessToken() returned: {If(System.String.IsNullOrEmpty(accessToken), "(empty — FAILED)", "token present")}")
                    End If

                    If SecondAPI Then
                        context.TokenExpiry_2 = DateTime.UtcNow.AddSeconds(GoogleOAuthHelper.token_life - 300) ' Set expiry 5 minutes before actual
                        context.DecodedAPI_2 = accessToken
                    Else
                        context.TokenExpiry = DateTime.UtcNow.AddSeconds(GoogleOAuthHelper.token_life - 300) ' Set expiry 5 minutes before actual
                        context.DecodedAPI = accessToken
                    End If
                Else
                    If context.INI_APIDebug Then WriteDebugError("[OAuth2 Debug] Using cached token (not expired).")
                End If

                Return accessToken

            Catch ex As System.OperationCanceledException When cancellationToken.IsCancellationRequested
                Throw
            Catch ex As System.Exception
                If IsHeadlessExecution OrElse TypeOf context Is IsolatedModelCallContext Then Throw
                ' Handle exceptions explicitly with System.Exception
                If context.INI_APIDebug Then WriteDebugError("[OAuth2 Debug] Exception in GetFreshAccessToken.", "", "", "", ex)
                If Not silent Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error while fetching an access token: " & ex.Message, "Error")
                End If
                If SecondAPI Then
                    context.DecodedAPI_2 = String.Empty
                Else
                    context.DecodedAPI = String.Empty
                End If
                Return String.Empty
            End Try

        End Function

        ''' <summary>
        ''' Escapes a string for safe injection into JSON or URL templates by encoding control characters and quotes/backslashes.
        ''' </summary>
        ''' <param name="input">Input string to escape.</param>
        ''' <param name="collapseSpaces">If <c>True</c>, collapses repeated spaces within each line while preserving indentation.</param>
        ''' <returns>Escaped string, or an empty string when <paramref name="input"/> is null/whitespace.</returns>
        Public Shared Function CleanString(ByVal input As String, Optional ByVal collapseSpaces As Boolean = True) As String
            ' If empty or whitespace only, return an empty string.
            If System.String.IsNullOrWhiteSpace(input) Then
                Return ""
            End If

            ' 1) First pass: escape into sbEscaped.
            Dim sbEscaped As New System.Text.StringBuilder(input.Length * 2)
            For Each c As Char In input
                Select Case AscW(c)
                    Case 8      ' backspace
                        sbEscaped.Append("\b")
                    Case 9      ' tab
                        sbEscaped.Append("\t")
                    Case 10     ' line feed
                        sbEscaped.Append("\n")
                    Case 12     ' form feed
                        sbEscaped.Append("\f")
                    Case 13     ' carriage return → normalized to "\n"
                        sbEscaped.Append("\n")
                    Case 34     ' double-quote → must become "\""
                        sbEscaped.Append("\""")
                    Case 92     ' backslash → "\\"
                        sbEscaped.Append("\\")
                    Case 0 To 31 ' other control codes → "\uXXXX"
                        sbEscaped.Append("\u" & AscW(c).ToString("X4"))
                    Case Else
                        sbEscaped.Append(c)
                End Select
            Next

            ' 2) Second pass: collapse spaces only when collapseSpaces = True.
            If collapseSpaces Then
                Dim raw As String = sbEscaped.ToString()
                Dim lines As String() = raw.Split(New String() {"\n"}, System.StringSplitOptions.None)
                Dim sbResult As New System.Text.StringBuilder(raw.Length)

                For i As Integer = 0 To lines.Length - 1
                    Dim line As String = lines(i)
                    ' Preserve leading spaces.
                    Dim indentLen As Integer = 0
                    While indentLen < line.Length AndAlso line(indentLen) = " "c
                        indentLen += 1
                    End While
                    Dim prefix As String = line.Substring(0, indentLen)
                    Dim rest As String = line.Substring(indentLen)

                    ' Collapse multiple spaces in the remainder.
                    Dim sbLine As New System.Text.StringBuilder(rest.Length)
                    Dim lastWasSpaceInner As Boolean = False
                    For Each c2 As Char In rest
                        If c2 = " "c Then
                            If Not lastWasSpaceInner Then
                                sbLine.Append(" "c)
                                lastWasSpaceInner = True
                            End If
                        Else
                            sbLine.Append(c2)
                            lastWasSpaceInner = False
                        End If
                    Next

                    sbResult.Append(prefix).Append(sbLine.ToString())
                    If i < lines.Length - 1 Then sbResult.Append("\n")
                Next

                Return sbResult.ToString()
            End If

            ' If collapseSpaces = False, return the escaped string.
            Return sbEscaped.ToString()
        End Function

        ''' <summary>
        ''' Estimates token usage by dividing character count by 4 and rounding up.
        ''' </summary>
        ''' <param name="text">Input text.</param>
        ''' <returns>Estimated token count.</returns>
        Public Shared Function EstimateTokenCount(text As String) As Integer
            ' Trim the text and handle edge cases
            If String.IsNullOrWhiteSpace(text) Then Return 0

            ' Estimate tokens: Average of 4 characters per token for English Language
            Dim charCount As Integer = text.Length
            Dim estimatedTokens As Integer = CInt(Math.Ceiling(charCount / 4.0))

            Return estimatedTokens
        End Function

    End Class
End Namespace
