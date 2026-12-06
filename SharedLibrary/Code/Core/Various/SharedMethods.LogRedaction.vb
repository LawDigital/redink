' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: SharedMethods.LogRedaction.vb
' Purpose: Filter copies of text at logging and diagnostic output boundaries.
' Architecture: Cache literal term matching by configuration. Preserve existing replacement markers.
' =============================================================================

Option Strict On
Option Explicit On

Namespace SharedLibrary
    Partial Public Class SharedMethods
        Private Const LogRedactionMarker As System.String = "[redacted]"
        Private Shared ReadOnly logFilterLock As New System.Object()
        Private Shared cachedLogTerms As System.String
        Private Shared cachedLogFilter As System.Text.RegularExpressions.Regex

        Public Shared Function RedactLogText(terms As System.String, value As System.String) As System.String
            If System.String.IsNullOrEmpty(value) OrElse System.String.IsNullOrWhiteSpace(terms) Then Return value
            Dim filter As System.Text.RegularExpressions.Regex
            SyncLock logFilterLock
                If Not System.String.Equals(terms, cachedLogTerms, System.StringComparison.Ordinal) Then
                    Dim alternatives As New System.Collections.Generic.List(Of System.String)()
                    For Each term In terms.Split(";"c).Select(Function(item) item.Trim()).Where(Function(item) item.Length > 0).
                        Distinct(System.StringComparer.OrdinalIgnoreCase).OrderByDescending(Function(item) item.Length)
                        alternatives.Add(LogTermPattern(term))
                    Next
                    cachedLogFilter = If(alternatives.Count = 0, Nothing, New System.Text.RegularExpressions.Regex(
                        System.Text.RegularExpressions.Regex.Escape(LogRedactionMarker) & "|" & System.String.Join("|", alternatives),
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant,
                        System.TimeSpan.FromSeconds(2)))
                    cachedLogTerms = terms
                End If
                filter = cachedLogFilter
            End SyncLock
            If filter Is Nothing Then Return value
            Try
                Return filter.Replace(value, LogRedactionMarker)
            Catch ex As System.Text.RegularExpressions.RegexMatchTimeoutException
                System.Diagnostics.Trace.TraceWarning("Log redaction timed out. The affected text was withheld.")
                Return LogRedactionMarker
            End Try
        End Function

        ' Match plain log text and JSON-escaped characters without decoding or changing unrelated text.
        Private Shared Function LogTermPattern(term As System.String) As System.String
            Dim pattern As New System.Text.StringBuilder()
            Dim afterSpace As System.Boolean
            For Each ch As System.Char In term
                If System.Char.IsWhiteSpace(ch) Then
                    If Not afterSpace Then pattern.Append("(?:[\s_-]|\\[nrt]|\\u(?:0020|000[9acd]|00a0))+")
                    afterSpace = True
                    Continue For
                End If
                afterSpace = False
                Dim alternatives As New System.Collections.Generic.List(Of System.String) From {
                    System.Text.RegularExpressions.Regex.Escape(ch.ToString())}
                For Each caseChar As System.Char In {System.Char.ToLowerInvariant(ch), System.Char.ToUpperInvariant(ch)}
                    Dim hex = System.Convert.ToInt32(caseChar).ToString("x4", System.Globalization.CultureInfo.InvariantCulture)
                    alternatives.Add("\\u" & hex)
                Next
                If ch = """"c OrElse ch = "\"c OrElse ch = "/"c Then alternatives.Add("\\" & alternatives(0))
                pattern.Append("(?:").Append(System.String.Join("|", alternatives.Distinct())).Append(")")
            Next
            Return pattern.ToString()
        End Function
    End Class
End Namespace
