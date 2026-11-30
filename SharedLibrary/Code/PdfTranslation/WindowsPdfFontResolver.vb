' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: WindowsPdfFontResolver.vb
' Purpose:
'   Resolves Windows fonts for PDF generation.
'
' Architecture:
'   Matches PDF face names to installed embeddable TrueType faces. Other host requests
'   use the existing resolver or the standard Windows family mappings.
' =============================================================================

Option Explicit On
Option Strict On
Option Infer On

Namespace Agents
    Public NotInheritable Class WindowsPdfFontResolver
        Implements PdfSharp.Fonts.IFontResolver

        Private Shared ReadOnly RegistrationLock As New System.Object()

        ' Keep the host resolver for other PDF tools. Translation can request a specific
        ' Windows face using only keys issued from this process-local installed-font map.
        Private legacyResolver As PdfSharp.Fonts.IFontResolver
        Private Const InstalledPrefix As System.String = "RedInk-PDF-installed:"
        Friend Const FallbackPrefix As System.String = "RedInk-PDF-fallback:"
        Private Shared ReadOnly Installed As New System.Lazy(Of System.Collections.Generic.Dictionary(Of System.String, System.String))(
            AddressOf ReadInstalledFaces)

        Private Shared Function FaceKey(name As System.String) As System.String
            Return System.Text.RegularExpressions.Regex.Replace(name, "[^\p{L}\p{Nd}]", "").ToLowerInvariant()
        End Function

        Private Shared Function ReadInstalledFaces() As System.Collections.Generic.Dictionary(Of System.String, System.String)
            Dim faces As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)
            Try
                For Each family In System.Windows.Media.Fonts.SystemFontFamilies
                    Try
                        For Each face In family.GetTypefaces()
                            Dim glyph As System.Windows.Media.GlyphTypeface = Nothing
                            If Not face.TryGetGlyphTypeface(glyph) OrElse Not glyph.FontUri.IsFile OrElse
                                Not System.String.Equals(System.IO.Path.GetExtension(glyph.FontUri.LocalPath), ".ttf", System.StringComparison.OrdinalIgnoreCase) OrElse
                                glyph.StyleSimulations <> System.Windows.Media.StyleSimulations.None Then Continue For
                            Select Case glyph.EmbeddingRights
                                Case System.Windows.Media.FontEmbeddingRight.Installable, System.Windows.Media.FontEmbeddingRight.Editable, System.Windows.Media.FontEmbeddingRight.PreviewAndPrint
                                    ' These rights permit embedding a subset of the outline font.
                                Case Else
                                    Continue For
                            End Select
                            For Each entry In glyph.Win32FamilyNames
                                Dim styleName As System.String = Nothing
                                If Not glyph.Win32FaceNames.TryGetValue(entry.Key, styleName) Then Continue For
                                Dim name = FaceKey(entry.Value)
                                Dim style = FaceKey(styleName)
                                faces(name & style) = glyph.FontUri.LocalPath
                                Select Case style
                                    Case "regular", "normal", "roman", "standard"
                                        faces(name) = glyph.FontUri.LocalPath
                                End Select
                            Next
                        Next
                    Catch ex As System.Exception When TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.UnauthorizedAccessException OrElse
                        TypeOf ex Is System.IO.FileFormatException OrElse TypeOf ex Is System.ArgumentException OrElse TypeOf ex Is System.NotSupportedException
                        Continue For
                    End Try
                Next
            Catch ex As System.Exception When TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.UnauthorizedAccessException OrElse TypeOf ex Is System.Security.SecurityException
                System.Diagnostics.Trace.TraceWarning("Windows font inventory incomplete: " & ex.GetType().Name)
            End Try
            Return faces
        End Function

        Friend Shared Function TryInstalledFont(name As System.String, size As System.Double, ByRef selected As System.String) As PdfSharp.Drawing.XFont
            Dim key = FaceKey(name)
            Dim path As System.String = Nothing
            If Not Installed.Value.TryGetValue(key, path) Then
                key = System.Text.RegularExpressions.Regex.Replace(key, "ps(?=bold|italic|oblique|mt$)|mt$", "")
                If Not Installed.Value.TryGetValue(key, path) Then Return Nothing
            End If
            Try
                Dim font As New PdfSharp.Drawing.XFont(InstalledPrefix & key, size, PdfSharp.Drawing.XFontStyleEx.Regular)
                selected = System.IO.Path.GetFileName(path)
                Return font
            Catch ex As System.Exception When TypeOf ex Is System.InvalidOperationException OrElse TypeOf ex Is System.IO.IOException OrElse
                TypeOf ex Is System.UnauthorizedAccessException OrElse TypeOf ex Is System.NotSupportedException
                Return Nothing
            End Try
        End Function

        Public Shared Function EnsureAvailable(Optional factory As System.Func(Of PdfSharp.Fonts.IFontResolver) = Nothing) As System.Boolean
            SyncLock RegistrationLock
                If PdfSharp.Fonts.GlobalFontSettings.FontResolver IsNot Nothing OrElse
                    PdfSharp.Fonts.GlobalFontSettings.FallbackFontResolver IsNot Nothing OrElse
                    PdfSharp.Fonts.GlobalFontSettings.UseWindowsFontsUnderWindows Then Return True

                Dim resolver As PdfSharp.Fonts.IFontResolver = If(factory Is Nothing, New WindowsPdfFontResolver(), factory())
                If resolver Is Nothing Then Return False
                If factory IsNot Nothing Then resolver = New WindowsPdfFontResolver() With {.legacyResolver = resolver}
                PdfSharp.Fonts.GlobalFontSettings.FontResolver = resolver
                Return True
            End SyncLock
        End Function

        Private Shared ReadOnly _fontCache As New System.Collections.Generic.Dictionary(Of System.String, System.Byte())(System.StringComparer.OrdinalIgnoreCase)

        ''' <summary>
        ''' Resolves a requested font family/style combination to a concrete font face key.
        ''' </summary>
        Public Function ResolveTypeface(familyName As String, bold As Boolean, italic As Boolean) As PdfSharp.Fonts.FontResolverInfo _
                Implements PdfSharp.Fonts.IFontResolver.ResolveTypeface

            If familyName.StartsWith(InstalledPrefix, System.StringComparison.OrdinalIgnoreCase) Then
                If Installed.Value.ContainsKey(familyName.Substring(InstalledPrefix.Length)) Then Return New PdfSharp.Fonts.FontResolverInfo(familyName)
                Return Nothing
            End If
            Dim explicitFallback = familyName.StartsWith(FallbackPrefix, System.StringComparison.OrdinalIgnoreCase)
            If explicitFallback Then
                familyName = familyName.Substring(FallbackPrefix.Length)
            ElseIf legacyResolver IsNot Nothing Then
                Return legacyResolver.ResolveTypeface(familyName, bold, italic)
            End If

            ' Map common family names to Windows font filenames
            Dim key As String = "arial.ttf"
            Select Case familyName.ToLowerInvariant()
                Case "arial", "helvetica"
                    If bold AndAlso italic Then
                        key = "arialbi.ttf"
                    ElseIf bold Then
                        key = "arialbd.ttf"
                    ElseIf italic Then
                        key = "ariali.ttf"
                    Else
                        key = "arial.ttf"
                    End If
                Case "times new roman", "times"
                    If bold AndAlso italic Then
                        key = "timesbi.ttf"
                    ElseIf bold Then
                        key = "timesbd.ttf"
                    ElseIf italic Then
                        key = "timesi.ttf"
                    Else
                        key = "times.ttf"
                    End If
                Case "courier new", "courier"
                    If bold AndAlso italic Then
                        key = "courbi.ttf"
                    ElseIf bold Then
                        key = "courbd.ttf"
                    ElseIf italic Then
                        key = "couri.ttf"
                    Else
                        key = "cour.ttf"
                    End If
                Case "segoe ui"
                    If bold AndAlso italic Then
                        key = "segoeuiz.ttf"
                    ElseIf bold Then
                        key = "segoeuib.ttf"
                    ElseIf italic Then
                        key = "segoeuii.ttf"
                    Else
                        key = "segoeui.ttf"
                    End If
                Case "calibri"
                    If bold AndAlso italic Then
                        key = "calibriz.ttf"
                    ElseIf bold Then
                        key = "calibrib.ttf"
                    ElseIf italic Then
                        key = "calibrii.ttf"
                    Else
                        key = "calibri.ttf"
                    End If
                Case "verdana"
                    If bold AndAlso italic Then
                        key = "verdanaz.ttf"
                    ElseIf bold Then
                        key = "verdanab.ttf"
                    ElseIf italic Then
                        key = "verdanai.ttf"
                    Else
                        key = "verdana.ttf"
                    End If
                Case "tahoma"
                    If bold Then
                        key = "tahomabd.ttf"
                    Else
                        key = "tahoma.ttf"
                    End If
                Case "georgia"
                    If bold AndAlso italic Then
                        key = "georgiaz.ttf"
                    ElseIf bold Then
                        key = "georgiab.ttf"
                    ElseIf italic Then
                        key = "georgiai.ttf"
                    Else
                        key = "georgia.ttf"
                    End If
                Case "trebuchet ms"
                    If bold AndAlso italic Then
                        key = "trebucbi.ttf"
                    ElseIf bold Then
                        key = "trebucbd.ttf"
                    ElseIf italic Then
                        key = "trebucit.ttf"
                    Else
                        key = "trebuc.ttf"
                    End If
                Case Else
                    If explicitFallback Then Return Nothing
                    ' Fallback to Arial
                    If bold Then
                        key = "arialbd.ttf"
                    Else
                        key = "arial.ttf"
                    End If
            End Select

            Return New PdfSharp.Fonts.FontResolverInfo(If(explicitFallback, FallbackPrefix & key, key))
        End Function

        ''' <summary>
        ''' Loads raw font bytes for a resolved face name from Windows font locations.
        ''' </summary>
        Public Function GetFont(faceName As String) As Byte() _
                Implements PdfSharp.Fonts.IFontResolver.GetFont

            SyncLock _fontCache
                If _fontCache.ContainsKey(faceName) Then Return _fontCache(faceName)
            End SyncLock

            Dim fontPath As System.String = Nothing
            If faceName.StartsWith(InstalledPrefix, System.StringComparison.OrdinalIgnoreCase) Then
                If Not Installed.Value.TryGetValue(faceName.Substring(InstalledPrefix.Length), fontPath) Then Return Nothing
            Else
                Dim fileName As System.String = faceName
                If faceName.StartsWith(FallbackPrefix, System.StringComparison.OrdinalIgnoreCase) Then
                    fileName = faceName.Substring(FallbackPrefix.Length)
                ElseIf legacyResolver IsNot Nothing Then
                    Return legacyResolver.GetFont(faceName)
                End If
                If fileName <> System.IO.Path.GetFileName(fileName) Then Return Nothing
                Dim fontsDir = System.Environment.GetFolderPath(System.Environment.SpecialFolder.Fonts)
                fontPath = System.IO.Path.Combine(fontsDir, fileName)
                If Not System.IO.File.Exists(fontPath) Then
                    fontPath = System.IO.Path.Combine(System.Environment.GetEnvironmentVariable("SystemRoot"), "Fonts", fileName)
                End If
            End If

            If System.IO.File.Exists(fontPath) Then
                Dim data = System.IO.File.ReadAllBytes(fontPath)
                SyncLock _fontCache
                    _fontCache(faceName) = data
                End SyncLock
                Return data
            End If

            ' Last resort: return Nothing — PdfSharp will throw a descriptive error
            Return Nothing
        End Function
    End Class
End Namespace
