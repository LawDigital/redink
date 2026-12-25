' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: SharedMethods.VarHelpers.vb
' Purpose: Provides small shared helper functions for common tasks used across the
'          library, including default INI path selection, file backup rename,
'          registry read/write, whitespace/newline normalization, environment
'          variable expansion for file paths, simple Base64/XOR encoding helpers,
'          and domain/workgroup checks.
'
' Architecture:
'  - INI path resolution: Selects a default INI path from `DefaultINIPaths` based
'    on substring matching of the provided key, then expands environment variables.
'  - File backup: Renames an existing file to the same path with a `.bak` suffix,
'    overwriting an existing `.bak` by deleting it first.
'  - Registry helpers: Writes and reads string values under a registry path,
'    selecting the hive by the path prefix.
'  - Text normalization: Removes CR/LF characters via `RemoveCR`.
'  - Path normalization: Expands environment variables and some additional
'    placeholder tokens, normalizes backslashes, and returns a full path.
'  - Encoding helpers: Decodes Base64 with URL-safe normalization; provides a
'    simple XOR encode/decode helper using a caller-provided term.
'  - Domain checks: Uses WMI (`Win32_ComputerSystem`) to read `Domain` and checks
'    it against the configured `alloweddomains` list.
'
' External Dependencies:
'  - Microsoft.Win32.Registry (registry access)
'  - System.Management (WMI query for domain/workgroup)
'  - System.Windows.Forms.MessageBox (error display)
'  - Internal helpers used here: `ShowCustomMessageBox`, `DefaultINIPaths`, `AN`,
'    and `alloweddomains`.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.IO
Imports System.Management
Imports System.Text.RegularExpressions
Imports System.Windows.Forms
Imports Microsoft.Win32
Imports SharedLibrary.SharedLibrary.SharedContext


Namespace SharedLibrary
    Partial Public Class SharedMethods


        ' Standard (dark theme):
        'SharedMethods.ApplyStandardDialogIcon(Me)

        ' Medium (light theme):
        'Menu1.Image = SharedMethods.GetLogoBitmap(ThisAddIn._context, SharedMethods.LogoType.Medium)

        ' Large:
        'picLogo.Image = SharedMethods.GetLogoBitmap(_context, SharedMethods.LogoType.Large)

        ' SharedMethods.GetLogoBitmap(SharedMethods.LogoType.Standard)


        ''' <summary>
        ''' Logo types that can be requested.
        ''' </summary>
        Public Enum LogoType
            Standard    ' Red_Ink_Logo (dark theme / default)
            Medium      ' Red_Ink_Logo_Medium (light theme)
            Large       ' Red_Ink_Logo_Large
        End Enum

        ''' <summary>
        ''' Cached logo path for Standard variant. Set during LoadConfig.
        ''' Supports file path, UNC path, or URL.
        ''' </summary>
        Public Shared INI_LogoPath_Cached As String = ""

        ''' <summary>
        ''' Cached logo path for Medium variant (light theme). Set during LoadConfig.
        ''' Supports file path, UNC path, or URL.
        ''' </summary>
        Public Shared INI_LogoPathMedium_Cached As String = ""

        ''' <summary>
        ''' Cached logo path for Large variant. Set during LoadConfig.
        ''' Supports file path, UNC path, or URL.
        ''' </summary>
        Public Shared INI_LogoPathLarge_Cached As String = ""

        ''' <summary>
        ''' Gets a logo bitmap from an external path (file, UNC, or URL) if configured and valid,
        ''' otherwise returns the appropriate embedded resource from SharedLibrary.
        ''' Uses the globally cached logo path values.
        ''' </summary>
        ''' <param name="logoType">Which logo type to retrieve.</param>
        ''' <returns>Valid Bitmap from external source or the embedded resource fallback.</returns>
        Public Shared Function GetLogoBitmap(logoType As LogoType, Optional RedInkLogo As Boolean = False) As System.Drawing.Bitmap
            Dim ownsResult As System.Boolean = False
            Return ResolveLogoBitmap(logoType, RedInkLogo, ownsResult)
        End Function

        Public Shared Function GetOwnedLogoBitmap(logoType As LogoType) As System.Drawing.Bitmap
            Dim ownsResult As System.Boolean
            Dim bitmap = ResolveLogoBitmap(logoType, False, ownsResult)
            If ownsResult Then Return bitmap
            Return New System.Drawing.Bitmap(bitmap)
        End Function

        Private Shared Function ResolveLogoBitmap(logoType As LogoType, redInkLogo As System.Boolean, ByRef ownsResult As System.Boolean) As System.Drawing.Bitmap
            ownsResult = False
            If Not redInkLogo Then
                Try

                    Dim logoPath As String = Nothing
                    Select Case logoType
                        Case LogoType.Standard
                            logoPath = ExpandEnvironmentVariables(If(INI_LogoPath_Cached, ""))
                        Case LogoType.Medium
                            logoPath = ExpandEnvironmentVariables(If(INI_LogoPathMedium_Cached, ""))
                        Case LogoType.Large
                            logoPath = ExpandEnvironmentVariables(If(INI_LogoPathLarge_Cached, ""))
                    End Select

                    If Not String.IsNullOrWhiteSpace(logoPath) Then
                        Dim bmp = LoadBitmapFromPath(logoPath)
                        If bmp IsNot Nothing AndAlso bmp.Width > 0 AndAlso bmp.Height > 0 Then
                            ownsResult = True
                            Return bmp
                        End If
                        bmp?.Dispose()
                    End If
                Catch
                End Try
            End If

            ' Fallback to embedded SharedLibrary resources
            Select Case logoType
                Case LogoType.Medium
                    Return My.Resources.Red_Ink_Logo_Medium
                Case LogoType.Large
                    Return My.Resources.Red_Ink_Logo_Large
                Case Else
                    Return My.Resources.Red_Ink_Logo
            End Select
        End Function

        Private Shared Function LoadBitmapFromPath(path As String) As System.Drawing.Bitmap
            Try
                ' URL (http/https)
                If path.StartsWith("http://", StringComparison.OrdinalIgnoreCase) OrElse
           path.StartsWith("https://", StringComparison.OrdinalIgnoreCase) Then
                    Using client As New System.Net.Http.HttpClient(New System.Net.Http.HttpClientHandler() With {.AllowAutoRedirect = False})
                        Dim bytes = client.GetByteArrayAsync(path).GetAwaiter().GetResult()
                        Using ms As New System.IO.MemoryStream(bytes)
                            Return New System.Drawing.Bitmap(ms)
                        End Using
                    End Using
                End If

                ' UNC or local file
                If path.StartsWith("\\", StringComparison.Ordinal) OrElse System.IO.File.Exists(path) Then
                    Dim bytes = System.IO.File.ReadAllBytes(path)
                    Using ms As New System.IO.MemoryStream(bytes)
                        Return New System.Drawing.Bitmap(ms)
                    End Using
                End If
            Catch
            End Try
            Return Nothing
        End Function

        ''' <summary>
        ''' Returns the default INI path for a given key by selecting the first matching entry from <c>DefaultINIPaths</c>
        ''' and expanding environment variables in the resulting path.
        ''' </summary>
        ''' <param name="key">A key string used to select the default INI path (substring match).</param>
        ''' <returns>The expanded default INI path.</returns>
        Public Shared Function GetDefaultINIPath(ByVal key As String) As String

            For Each entry In DefaultINIPaths
                If key.Contains(entry.Key) Then
                    Return ExpandEnvironmentVariables(entry.Value)
                End If
            Next
            Return ExpandEnvironmentVariables(DefaultINIPaths.Values.First())
        End Function


        ''' <summary>
        ''' Renames the file at <paramref name="filePath"/> to <c>filePath + ".bak"</c>, deleting an existing
        ''' <c>.bak</c> file first if present.
        ''' </summary>
        ''' <param name="filePath">The path of the file to rename.</param>
        ''' <returns><c>True</c> on success; otherwise <c>False</c>.</returns>
        Public Shared Function RenameFileToBak(filePath As String) As Boolean
            Try
                ' Rename the file to a .bak file
                Dim bakFilePath As String = filePath & ".bak"
                If File.Exists(bakFilePath) Then
                    File.Delete(bakFilePath)
                End If
                File.Move(filePath, bakFilePath)
                Return True
            Catch ex As Exception
                ShowCustomMessageBox($"Error renaming file to .bak: {ex.Message}")
                Return False
            End Try

        End Function


        Public Shared Function GenerateRandomText(ByVal targetLength As Integer) As String
            If targetLength <= 0 Then
                Return String.Empty
            End If

            Dim words As String() = {
        "the", "and", "to", "of", "a", "in", "that", "is", "for", "on",
        "with", "as", "by", "this", "from", "or", "be", "are", "it", "an",
        "which", "at", "we", "can", "has", "have", "will", "not", "one",
        "all", "their", "more", "about", "when", "there", "use", "used",
        "such", "other", "some", "time", "each", "many", "these", "may",
        "like", "well", "very", "into", "over", "after", "before"
    }

            Dim random As New System.Random()
            Dim builder As New System.Text.StringBuilder(targetLength + 100)

            Dim currentParagraphLength As Integer = 0
            Dim paragraphTargetLength As Integer = random.Next(250, 500)

            While builder.Length < targetLength
                Dim word As String = words(random.Next(words.Length))

                If builder.Length > 0 Then
                    builder.Append(" ")
                    currentParagraphLength += 1
                End If

                builder.Append(word)
                currentParagraphLength += word.Length

                ' Insert paragraph breaks when paragraph size is reached
                If currentParagraphLength >= paragraphTargetLength AndAlso builder.Length < targetLength - 2 Then
                    builder.Append(System.Environment.NewLine)
                    builder.Append(System.Environment.NewLine)

                    currentParagraphLength = 0
                    paragraphTargetLength = random.Next(250, 500)
                End If
            End While

            ' Trim to exact requested length
            If builder.Length > targetLength Then
                builder.Length = targetLength
            End If

            Return builder.ToString()
        End Function

        Public Shared Function NormalizeRegexOptionFlags(optionChars As System.String) As System.String
            Dim input As System.String = If(optionChars, System.String.Empty).Trim().ToLowerInvariant()
            Dim sb As New System.Text.StringBuilder()

            If input.Contains("i"c) Then sb.Append("i")
            If input.Contains("m"c) Then sb.Append("m")
            If input.Contains("s"c) Then sb.Append("s")
            If input.Contains("c"c) Then sb.Append("c")
            If input.Contains("r"c) Then sb.Append("r")
            If input.Contains("e"c) Then sb.Append("e")

            Return sb.ToString()
        End Function

        Public Shared Function ParseRegexOptionFlags(optionChars As System.String) As System.Text.RegularExpressions.RegexOptions
            Dim normalized As System.String = NormalizeRegexOptionFlags(optionChars)
            Dim regexOptions As System.Text.RegularExpressions.RegexOptions = System.Text.RegularExpressions.RegexOptions.None

            If normalized.Contains("i"c) Then regexOptions = regexOptions Or System.Text.RegularExpressions.RegexOptions.IgnoreCase
            If normalized.Contains("m"c) Then regexOptions = regexOptions Or System.Text.RegularExpressions.RegexOptions.Multiline
            If normalized.Contains("s"c) Then regexOptions = regexOptions Or System.Text.RegularExpressions.RegexOptions.Singleline
            If normalized.Contains("c"c) Then regexOptions = regexOptions Or System.Text.RegularExpressions.RegexOptions.Compiled
            If normalized.Contains("r"c) Then regexOptions = regexOptions Or System.Text.RegularExpressions.RegexOptions.RightToLeft
            If normalized.Contains("e"c) Then regexOptions = regexOptions Or System.Text.RegularExpressions.RegexOptions.ExplicitCapture

            Return regexOptions
        End Function

        Public Shared Function BuildSafeTextSample(sourceText As System.String,
                                                   maxLength As System.Int32,
                                                   ByRef wasTruncated As System.Boolean) As System.String
            Dim text As System.String = If(sourceText, System.String.Empty)
            wasTruncated = False

            If text.Length <= maxLength Then
                Return text
            End If

            wasTruncated = True
            Return text.Substring(0, maxLength)
        End Function

        Public Shared Function PreviewDisplayText(value As System.String, maxLength As System.Int32) As System.String
            Dim text As System.String = If(value, System.String.Empty)
            text = text.Replace(vbCr, "\r").Replace(vbLf, "\n")

            If text.Length <= maxLength Then
                Return text
            End If

            Return text.Substring(0, maxLength) & "..."
        End Function

        Public Shared Function DescribeRegexReplacement(replacement As System.String, searchOnly As System.Boolean) As System.String
            If searchOnly Then
                Return "(search only)"
            End If

            If replacement Is Nothing Then
                Return "(none)"
            End If

            If replacement.Length = 0 Then
                Return "(empty - matches will be deleted)"
            End If

            Return PreviewDisplayText(replacement, 120)
        End Function

        Public Shared Function BuildRegexLlmRequestPrompt(nlInstruction As System.String,
                                                          hostApplicationName As System.String,
                                                          scopeForLlm As System.String,
                                                          sampleText As System.String,
                                                          sampleWasTruncated As System.Boolean,
                                                          lastPattern As System.String,
                                                          lastOptions As System.String,
                                                          lastReplace As System.String,
                                                          Optional hostCapabilities As System.String = "") As System.String
            Dim prompt As New System.Text.StringBuilder()
            prompt.AppendLine("Create a regex suggestion for the following Office add-in request.")
            prompt.AppendLine()
            prompt.AppendLine("User instruction:")
            prompt.AppendLine(If(nlInstruction, System.String.Empty).Trim())
            prompt.AppendLine()
            prompt.AppendLine("Host application: " & If(hostApplicationName, System.String.Empty))
            prompt.AppendLine("Current scope: " & If(scopeForLlm, System.String.Empty))

            If Not System.String.IsNullOrWhiteSpace(hostCapabilities) Then
                prompt.AppendLine("Host capabilities/limitations: " & hostCapabilities)
            End If

            prompt.AppendLine("Sample truncated: " & sampleWasTruncated.ToString())
            prompt.AppendLine("Cached LastRegexPattern: " & If(lastPattern, System.String.Empty))
            prompt.AppendLine("Cached LastRegexOptions: " & If(lastOptions, System.String.Empty))
            prompt.AppendLine("Cached LastRegexReplace: " & If(lastReplace, System.String.Empty))
            prompt.AppendLine()
            prompt.AppendLine("<TEXTSAMPLE>")
            prompt.AppendLine(If(sampleText, System.String.Empty))
            prompt.AppendLine("</TEXTSAMPLE>")

            Return prompt.ToString()
        End Function

        Public Shared Function GetJsonBooleanValue(token As Newtonsoft.Json.Linq.JToken,
                                                   defaultValue As System.Boolean) As System.Boolean
            If token Is Nothing OrElse token.Type = Newtonsoft.Json.Linq.JTokenType.Null Then
                Return defaultValue
            End If

            Try
                If token.Type = Newtonsoft.Json.Linq.JTokenType.Boolean Then
                    Return token.ToObject(Of System.Boolean)()
                End If
            Catch
            End Try

            Dim parsed As System.Boolean
            If System.Boolean.TryParse(token.ToString(), parsed) Then
                Return parsed
            End If

            Return defaultValue
        End Function

        Public Shared Function GetConflictingRegexStepMessage(patterns() As System.String,
                                                              replacements() As System.String) As System.String
            If patterns Is Nothing OrElse replacements Is Nothing Then
                Return System.String.Empty
            End If

            Dim stepCount As System.Int32 = System.Math.Min(patterns.Length, replacements.Length)

            For i As System.Int32 = 0 To stepCount - 1
                For j As System.Int32 = i + 1 To stepCount - 1
                    If System.String.Equals(patterns(i), patterns(j), System.StringComparison.Ordinal) AndAlso
                       Not System.String.Equals(replacements(i), replacements(j), System.StringComparison.Ordinal) Then
                        Return "The same regex pattern appears more than once with different replacements." &
                               System.Environment.NewLine &
                               System.Environment.NewLine &
                               "Pattern: " & patterns(i) &
                               System.Environment.NewLine &
                               "Step " & (i + 1).ToString() & " replacement: " & If(replacements(i), System.String.Empty) &
                               System.Environment.NewLine &
                               "Step " & (j + 1).ToString() & " replacement: " & If(replacements(j), System.String.Empty) &
                               System.Environment.NewLine &
                               System.Environment.NewLine &
                               "This cannot run deterministically in sequential mode. Use more specific patterns instead."
                    End If
                Next
            Next

            Return System.String.Empty
        End Function

        ''' <summary>
        ''' Writes a string value to the Windows registry at <paramref name="regPath"/> using the default (unnamed) value.     ''' </summary>
        ''' <param name="regPath">Registry path including hive name (e.g., <c>HKEY_CURRENT_USER\...</c>).</param>
        ''' <param name="regValue">Value to write; CR/LF is removed via <see cref="RemoveCR"/>.</param>
        Public Shared Sub WriteToRegistry(ByVal regPath As String, ByVal regValue As String)
            Try
                ' Remove carriage returns from the value
                regValue = RemoveCR(regValue)

                ' Split the registry path into hive and subkey
                Dim hiveName As String = regPath.Split("\"c)(0)
                Dim subKeyPath As String = String.Join("\", regPath.Split("\"c).Skip(1))

                Dim registryHive As RegistryKey

                ' Determine the appropriate registry hive
                Select Case hiveName.ToUpper()
                    Case "HKEY_CURRENT_USER"
                        registryHive = Registry.CurrentUser
                    Case "HKEY_LOCAL_MACHINE"
                        registryHive = Registry.LocalMachine
                    Case "HKEY_CLASSES_ROOT"
                        registryHive = Registry.ClassesRoot
                    Case "HKEY_USERS"
                        registryHive = Registry.Users
                    Case "HKEY_CURRENT_CONFIG"
                        registryHive = Registry.CurrentConfig
                    Case Else
                        Throw New ArgumentException("Unsupported registry hive: " & hiveName)
                End Select

                ' Write the value to the registry
                Using subKey As RegistryKey = registryHive.CreateSubKey(subKeyPath, True)
                    If subKey Is Nothing Then
                        Throw New Exception("Unable to open or create the registry key at: " & regPath)
                    End If
                    subKey.SetValue("", regValue, RegistryValueKind.String)
                End Using

                ShowCustomMessageBox($"Written value '{regValue}' to the registry at '{regPath}.'")

            Catch ex As Exception
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox($"Error: Unable to write to the registry at '{regPath}'. {ex.Message}", "Error")
            End Try
        End Sub


        ' Machine configuration is shared across Office bitness. Prefer the native 64-bit
        ' policy on 64-bit Windows, then a 32-bit deployment, then the legacy user value.
        Public Shared Function GetConfigurationRegistryValue(valueName As System.String) As System.String
            Dim views As Microsoft.Win32.RegistryView() = If(System.Environment.Is64BitOperatingSystem,
                New Microsoft.Win32.RegistryView() {Microsoft.Win32.RegistryView.Registry64, Microsoft.Win32.RegistryView.Registry32},
                New Microsoft.Win32.RegistryView() {Microsoft.Win32.RegistryView.Registry32})
            For Each view As Microsoft.Win32.RegistryView In views
                Try
                    Using machine As Microsoft.Win32.RegistryKey = Microsoft.Win32.RegistryKey.OpenBaseKey(Microsoft.Win32.RegistryHive.LocalMachine, view)
                        Using key As Microsoft.Win32.RegistryKey = machine.OpenSubKey("Software\" & AN3, False)
                            Dim value As System.Object = key?.GetValue(valueName)
                            If TypeOf value Is System.String OrElse (valueName = "NoLocalConfig" AndAlso TypeOf value Is System.Int32) Then
                                Dim result As System.String = RemoveCR(value.ToString())
                                If result.Length > 0 Then Return result
                            End If
                        End Using
                    End Using
                Catch ex As System.Exception When TypeOf ex Is System.Security.SecurityException OrElse
                     TypeOf ex Is System.UnauthorizedAccessException OrElse TypeOf ex Is System.IO.IOException
                    WritePathResolutionDiagnostic("machine_configuration_read_failed", "value=" & valueName & ";view=" & view.ToString(), ex)
                End Try
            Next
            Return GetFromRegistry(RegPath_Base, valueName, True)
        End Function

        Public Shared Function RegistryConfigurationHasPriority() As System.Boolean
            Select Case GetConfigurationRegistryValue("NoLocalConfig").ToLowerInvariant()
                Case "1", "true", "yes", "on"
                    Return True
                Case "0", "false", "no", "off"
                    Return False
                Case Else
                    Return RegPath_IniPrio
            End Select
        End Function

        ''' <summary>
        ''' Reads a value from the Windows registry.
        ''' </summary>
        ''' <param name="registryPath">Registry path including hive name (e.g., <c>HKEY_CURRENT_USER\...</c>).</param>
        ''' <param name="valueName">Name of the value to read.</param>
        ''' <param name="suppressErrors">If <c>True</c>, suppresses error message boxes and returns an empty string on failure.</param>
        ''' <returns>The registry value as a string with CR/LF removed, or an empty string on failure/not found.</returns>
        Public Shared Function GetFromRegistry(registryPath As String, valueName As String, Optional suppressErrors As Boolean = False) As String
            Try
                If String.IsNullOrWhiteSpace(registryPath) Then
                    Return ""
                End If

                ' Split the registry path into hive and subkey
                Dim hiveName As String = registryPath.Split("\"c)(0)
                If String.IsNullOrWhiteSpace(hiveName) OrElse registryPath.Length <= hiveName.Length Then
                    Return ""
                End If

                Dim subKeyPath As String = registryPath.Substring(hiveName.Length + 1)

                ' Determine the registry hive
                Dim hive As RegistryKey = Nothing
                Select Case hiveName.ToUpperInvariant()
                    Case "HKEY_CURRENT_USER"
                        hive = Registry.CurrentUser
                    Case "HKEY_LOCAL_MACHINE"
                        hive = Registry.LocalMachine
                    Case "HKEY_CLASSES_ROOT"
                        hive = Registry.ClassesRoot
                    Case "HKEY_USERS"
                        hive = Registry.Users
                    Case "HKEY_CURRENT_CONFIG"
                        hive = Registry.CurrentConfig
                    Case Else
                        Return ""
                End Select

                If hive Is Nothing OrElse String.IsNullOrWhiteSpace(subKeyPath) Then
                    Return ""
                End If

                ' Registry reads are intentionally silent.
                Using subKey As RegistryKey = hive.OpenSubKey(subKeyPath)
                    If subKey Is Nothing Then
                        Return ""
                    End If

                    Return RemoveCR(subKey.GetValue(valueName, Nothing)?.ToString())
                End Using

            Catch
                Return ""
            End Try
        End Function

        ''' <summary>
        ''' Removes CR/LF characters from a string and trims leading/trailing whitespace.
        ''' </summary>
        ''' <param name="inputtext">Input text.</param>
        ''' <returns>Text with CR/LF removed, or an empty string if <paramref name="inputtext"/> is <c>Nothing</c>.</returns>
        Public Shared Function RemoveCR(ByVal inputtext As String) As String
            If inputtext IsNot Nothing Then
                inputtext = inputtext.Trim()
                inputtext = inputtext.Replace(vbCr, "")
                inputtext = inputtext.Replace(vbLf, "")
                inputtext = inputtext.Replace(vbCrLf, "")
                inputtext = inputtext.Trim()
            Else
                inputtext = ""
            End If
            Return inputtext
        End Function

        ''' <summary>
        ''' Returns <c>True</c> if <paramref name="str"/> is <c>Nothing</c>, empty, or consists only of whitespace.
        ''' </summary>
        ''' <param name="str">Input string.</param>
        ''' <returns><c>True</c> if the string is <c>Nothing</c>, empty, or whitespace; otherwise <c>False</c>.</returns>
        Public Shared Function IsEmptyOrBlank(ByVal str As String) As Boolean
            ' Check if the string is empty or consists only of whitespace
            Return String.IsNullOrWhiteSpace(str)
        End Function



        Public Shared Function GetDictionaryFilePath(ByVal context As ISharedContext,
                                                     Optional ByVal localDictionary As Boolean = False) As String
            If context Is Nothing Then Return ""

            Dim configuredPath As String = If(localDictionary, context.INI_DictionaryPathLocal, context.INI_DictionaryPath)
            Return ExpandEnvironmentVariables(configuredPath)
        End Function

        Private NotInheritable Class TranslationDictionarySegment
            Public Property Header As System.String
            Public Property TargetLanguage As System.String
            Public Property Name As System.String
            Public Property Content As System.String
            Public Property IsLanguageCommon As System.Boolean
        End Class

        Private NotInheritable Class TranslationDictionaryDocument
            Public Property GlobalContent As System.String = System.String.Empty
            Public ReadOnly Property Segments As New System.Collections.Generic.List(Of TranslationDictionarySegment)()
        End Class

        Public Shared Function GetTranslationDictionaryText(ByVal context As ISharedContext,
                                                             Optional ByVal targetLanguage As System.String = "") As System.String
            Return GetTranslationDictionaryText(context, targetLanguage, Nothing)
        End Function

        Public Shared Function GetTranslationDictionaryText(ByVal context As ISharedContext,
                                                              ByVal targetLanguage As System.String,
                                                              ByVal selectedSegmentKeys As System.Collections.Generic.HashSet(Of System.String)) As System.String
            If context Is Nothing Then Return System.String.Empty

            Dim globalDictionary As System.String = ReadTranslationDictionaryFile(GetDictionaryFilePath(context, False))
            Dim userDictionary As System.String = ReadTranslationDictionaryFile(GetDictionaryFilePath(context, True))

            globalDictionary = FilterTranslationDictionary(globalDictionary, targetLanguage, selectedSegmentKeys)
            userDictionary = FilterTranslationDictionary(userDictionary, targetLanguage, selectedSegmentKeys)

            Dim parts As New System.Collections.Generic.List(Of System.String)()
            If Not System.String.IsNullOrWhiteSpace(globalDictionary) Then
                parts.Add("<globaldictionary>" & globalDictionary & "</globaldictionary>")
            End If
            If Not System.String.IsNullOrWhiteSpace(userDictionary) Then
                Dim userPrefix As System.String = If(parts.Count > 0, "(the userdictionary takes precedence) ", System.String.Empty)
                parts.Add("<userdictionary>" & userPrefix & userDictionary & "</userdictionary>")
            End If
            Return System.String.Join(" ", parts)
        End Function

        Private Shared Function GetRelevantTranslationDictionarySegments(ByVal context As ISharedContext,
                                                                          ByVal targetLanguage As System.String) As System.Collections.Generic.List(Of TranslationDictionarySegment)
            Dim result As New System.Collections.Generic.List(Of TranslationDictionarySegment)()
            If context Is Nothing Then Return result
            Dim seen As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim sources As System.String() = {
                ReadTranslationDictionaryFile(GetDictionaryFilePath(context, False)),
                ReadTranslationDictionaryFile(GetDictionaryFilePath(context, True))
            }
            For Each source As System.String In sources
                Dim document As TranslationDictionaryDocument = ParseTranslationDictionaryDocument(source, targetLanguage)
                For Each segment As TranslationDictionarySegment In document.Segments
                    If segment.IsLanguageCommon Then Continue For
                    If Not System.String.IsNullOrWhiteSpace(segment.TargetLanguage) AndAlso
                       Not LanguageNamesMatch(segment.TargetLanguage, targetLanguage) Then Continue For
                    Dim key As System.String = segment.Header
                    If Not System.String.IsNullOrWhiteSpace(key) AndAlso seen.Add(key) Then result.Add(segment)
                Next
            Next
            Return result
        End Function

        Public Shared Function GetTranslationDictionarySegmentCatalog(ByVal context As ISharedContext) As System.String
            If context Is Nothing Then Return System.String.Empty
            Dim byLanguage As New System.Collections.Generic.SortedDictionary(Of System.String, System.Collections.Generic.SortedSet(Of System.String))(System.StringComparer.OrdinalIgnoreCase)
            Dim sources As System.String() = {ReadTranslationDictionaryFile(GetDictionaryFilePath(context, False)), ReadTranslationDictionaryFile(GetDictionaryFilePath(context, True))}
            For Each source As System.String In sources
                Dim document As TranslationDictionaryDocument = ParseTranslationDictionaryDocument(source, System.String.Empty)
                For Each segment As TranslationDictionarySegment In document.Segments
                    If segment Is Nothing OrElse segment.IsLanguageCommon OrElse System.String.IsNullOrWhiteSpace(segment.TargetLanguage) OrElse System.String.IsNullOrWhiteSpace(segment.Name) Then Continue For
                    Dim names As System.Collections.Generic.SortedSet(Of System.String) = Nothing
                    If Not byLanguage.TryGetValue(segment.TargetLanguage.Trim(), names) Then
                        names = New System.Collections.Generic.SortedSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
                        byLanguage.Add(segment.TargetLanguage.Trim(), names)
                    End If
                    names.Add(segment.Name.Trim())
                Next
            Next
            Dim lines As New System.Collections.Generic.List(Of System.String)()
            For Each entry As System.Collections.Generic.KeyValuePair(Of System.String, System.Collections.Generic.SortedSet(Of System.String)) In byLanguage
                lines.Add(entry.Key & ": " & System.String.Join(", ", entry.Value))
            Next
            Return System.String.Join("; ", lines)
        End Function

        Private Const TranslationDictionarySegmentSelectionsSettingName As System.String = "DictionarySegmentSelections"
        Private Const TranslatorWidgetDictionarySegmentsSettingName As System.String = "TranslatorWidgetDictionarySegments"

        Private Shared Function LoadPersistedTranslationDictionarySegmentSelections() As System.Collections.Generic.HashSet(Of System.String)
            Dim result As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Try
                Dim rawValue As System.Object = My.Settings.Item(TranslationDictionarySegmentSelectionsSettingName)
                Dim raw As System.String = System.Convert.ToString(rawValue)
                If System.String.IsNullOrWhiteSpace(raw) Then Return result

                Dim values As System.Collections.Generic.List(Of System.String) =
                    Newtonsoft.Json.JsonConvert.DeserializeObject(Of System.Collections.Generic.List(Of System.String))(raw)
                If values Is Nothing Then Return result

                For Each value As System.String In values
                    If Not System.String.IsNullOrWhiteSpace(value) Then result.Add(value.Trim())
                Next
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("Could not load persisted dictionary segment selections: " & ex.Message)
            End Try
            Return result
        End Function

        Private Shared Sub SavePersistedTranslationDictionarySegmentSelections(
            ByVal available As System.Collections.Generic.IEnumerable(Of TranslationDictionarySegment),
            ByVal selected As System.Collections.Generic.HashSet(Of System.String))

            Try
                Dim persisted As System.Collections.Generic.HashSet(Of System.String) =
                    LoadPersistedTranslationDictionarySegmentSelections()

                ' Replace only the selection for the currently displayed language.
                ' Selections for other target languages remain untouched.
                If available IsNot Nothing Then
                    For Each segment As TranslationDictionarySegment In available
                        If segment IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(segment.Header) Then
                            persisted.Remove(segment.Header.Trim())
                        End If
                    Next
                End If

                If selected IsNot Nothing Then
                    For Each key As System.String In selected
                        If Not System.String.IsNullOrWhiteSpace(key) Then persisted.Add(key.Trim())
                    Next
                End If

                Dim ordered As New System.Collections.Generic.List(Of System.String)(persisted)
                ordered.Sort(System.StringComparer.OrdinalIgnoreCase)
                My.Settings.Item(TranslationDictionarySegmentSelectionsSettingName) =
                    Newtonsoft.Json.JsonConvert.SerializeObject(ordered, Newtonsoft.Json.Formatting.None)
                My.Settings.Save()
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("Could not save persisted dictionary segment selections: " & ex.Message)
            End Try
        End Sub

        Private Shared Function LoadPersistedTranslationDictionarySegmentSelections(ByVal settingName As System.String) As System.Collections.Generic.HashSet(Of System.String)
            Dim result As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            If System.String.IsNullOrWhiteSpace(settingName) Then Return result
            Try
                Dim rawValue As System.Object = My.Settings.Item(settingName)
                Dim raw As System.String = System.Convert.ToString(rawValue)
                If System.String.IsNullOrWhiteSpace(raw) Then Return result

                Dim values As System.Collections.Generic.List(Of System.String) =
                    Newtonsoft.Json.JsonConvert.DeserializeObject(Of System.Collections.Generic.List(Of System.String))(raw)
                If values Is Nothing Then Return result

                For Each value As System.String In values
                    If Not System.String.IsNullOrWhiteSpace(value) Then result.Add(value.Trim())
                Next
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("Could not load persisted dictionary segment selections from '" & settingName & "': " & ex.Message)
            End Try
            Return result
        End Function

        Private Shared Sub SavePersistedTranslationDictionarySegmentSelections(
            ByVal settingName As System.String,
            ByVal available As System.Collections.Generic.IEnumerable(Of TranslationDictionarySegment),
            ByVal selected As System.Collections.Generic.HashSet(Of System.String))

            If System.String.IsNullOrWhiteSpace(settingName) Then Return
            Try
                Dim persisted As System.Collections.Generic.HashSet(Of System.String) =
                    LoadPersistedTranslationDictionarySegmentSelections(settingName)

                If available IsNot Nothing Then
                    For Each segment As TranslationDictionarySegment In available
                        If segment IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(segment.Header) Then
                            persisted.Remove(segment.Header.Trim())
                        End If
                    Next
                End If

                If selected IsNot Nothing Then
                    For Each key As System.String In selected
                        If Not System.String.IsNullOrWhiteSpace(key) Then persisted.Add(key.Trim())
                    Next
                End If

                Dim ordered As New System.Collections.Generic.List(Of System.String)(persisted)
                ordered.Sort(System.StringComparer.OrdinalIgnoreCase)
                My.Settings.Item(settingName) =
                    Newtonsoft.Json.JsonConvert.SerializeObject(ordered, Newtonsoft.Json.Formatting.None)
                My.Settings.Save()
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("Could not save persisted dictionary segment selections to '" & settingName & "': " & ex.Message)
            End Try
        End Sub

        Public Shared Function HasTranslatorWidgetDictionarySegments(ByVal context As ISharedContext,
                                                                     ByVal targetLanguage As System.String) As System.Boolean
            Return GetRelevantTranslationDictionarySegments(context, targetLanguage).Count > 0
        End Function

        Public Shared Function GetTranslatorWidgetDictionarySegments(ByVal context As ISharedContext,
                                                                      ByVal targetLanguage As System.String) As System.Collections.Generic.HashSet(Of System.String)
            Dim result As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim available As System.Collections.Generic.List(Of TranslationDictionarySegment) =
                GetRelevantTranslationDictionarySegments(context, targetLanguage)
            If available.Count = 0 Then Return result

            Dim persisted As System.Collections.Generic.HashSet(Of System.String) =
                LoadPersistedTranslationDictionarySegmentSelections(TranslatorWidgetDictionarySegmentsSettingName)
            For Each segment As TranslationDictionarySegment In available
                If segment IsNot Nothing AndAlso
                   Not System.String.IsNullOrWhiteSpace(segment.Header) AndAlso
                   persisted.Contains(segment.Header.Trim()) Then
                    result.Add(segment.Header.Trim())
                End If
            Next
            Return result
        End Function

        Public Shared Function GetTranslatorWidgetDictionarySegmentSummary(ByVal context As ISharedContext,
                                                                            ByVal targetLanguage As System.String) As System.String
            Dim available As System.Collections.Generic.List(Of TranslationDictionarySegment) =
                GetRelevantTranslationDictionarySegments(context, targetLanguage)
            If available.Count = 0 Then Return System.String.Empty

            Dim selected As System.Collections.Generic.HashSet(Of System.String) =
                GetTranslatorWidgetDictionarySegments(context, targetLanguage)
            Dim names As New System.Collections.Generic.List(Of System.String)()
            For Each segment As TranslationDictionarySegment In available
                If segment IsNot Nothing AndAlso
                   Not System.String.IsNullOrWhiteSpace(segment.Header) AndAlso
                   selected.Contains(segment.Header.Trim()) Then
                    names.Add(If(System.String.IsNullOrWhiteSpace(segment.Name), segment.Header.Trim(), segment.Name.Trim()))
                End If
            Next
            Return System.String.Join(", ", names)
        End Function

        Public Shared Function SelectTranslatorWidgetDictionarySegments(ByVal context As ISharedContext,
                                                                         ByVal title As System.String,
                                                                         ByVal targetLanguage As System.String,
                                                                         ByRef cancelled As System.Boolean) As System.Collections.Generic.HashSet(Of System.String)
            cancelled = False
            Dim result As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            Dim available As System.Collections.Generic.List(Of TranslationDictionarySegment) =
                GetRelevantTranslationDictionarySegments(context, targetLanguage)
            If available.Count = 0 Then Return result

            Dim models As New System.Collections.Generic.List(Of ModelConfig)()
            For Each segment As TranslationDictionarySegment In available
                models.Add(New ModelConfig() With {
                    .Model = segment.Header,
                    .ModelDescription = segment.Name
                })
            Next

            Dim preselected As System.Collections.Generic.HashSet(Of System.String) =
                GetTranslatorWidgetDictionarySegments(context, targetLanguage)

            Using selector As New MultiModelSelectorForm(
                models,
                Nothing,
                If(System.String.IsNullOrWhiteSpace(title), "Translation dictionary", title),
                False,
                preselected,
                "Select optional dictionary segments for this Translator widget. Global entries and [" & targetLanguage.Trim() & "] are always included.")
                Dim ownerWnd As System.Windows.Forms.IWin32Window = ResolveSameThreadDialogOwner()
                Dim dialogResult As System.Windows.Forms.DialogResult =
                    If(ownerWnd IsNot Nothing, selector.ShowDialog(ownerWnd), selector.ShowDialog())
                If dialogResult <> System.Windows.Forms.DialogResult.OK Then
                    cancelled = True
                    Return GetTranslatorWidgetDictionarySegments(context, targetLanguage)
                End If

                For Each selectedModel As ModelConfig In selector.SelectedModels
                    If Not System.String.IsNullOrWhiteSpace(selectedModel.Model) Then result.Add(selectedModel.Model.Trim())
                Next
            End Using

            SavePersistedTranslationDictionarySegmentSelections(
                TranslatorWidgetDictionarySegmentsSettingName,
                available,
                result)
            Return result
        End Function

        Public Shared Function ResolveInteractiveTranslationDictionarySegments(ByVal context As ISharedContext,
                                                                                ByVal title As System.String,
                                                                                ByVal targetLanguage As System.String,
                                                                                ByRef cancelled As System.Boolean) As System.Collections.Generic.HashSet(Of System.String)
            cancelled = False
            Dim emptyResult As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            If context Is Nothing OrElse Not context.INI_DictionarySegmentPrompt Then Return emptyResult

            Dim available As System.Collections.Generic.List(Of TranslationDictionarySegment) =
                GetRelevantTranslationDictionarySegments(context, targetLanguage)
            If available.Count = 0 Then Return emptyResult

            Dim models As New System.Collections.Generic.List(Of ModelConfig)()
            Dim availableHeaders As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            For Each segment As TranslationDictionarySegment In available
                models.Add(New ModelConfig() With {
                    .Model = segment.Header,
                    .ModelDescription = segment.Name
                })
                If Not System.String.IsNullOrWhiteSpace(segment.Header) Then availableHeaders.Add(segment.Header.Trim())
            Next

            Dim persisted As System.Collections.Generic.HashSet(Of System.String) =
                LoadPersistedTranslationDictionarySegmentSelections()
            Dim preselected As New System.Collections.Generic.List(Of System.String)()
            For Each key As System.String In persisted
                If availableHeaders.Contains(key) Then preselected.Add(key)
            Next

            Using selector As New MultiModelSelectorForm(
                models,
                Nothing,
                If(System.String.IsNullOrWhiteSpace(title), "Translation dictionary", title),
                False,
                preselected,
                "Select one or more dictionary segments. General entries for the target language are always included.")
                Dim ownerWnd As System.Windows.Forms.IWin32Window = ResolveSameThreadDialogOwner()
                Dim dialogResult As System.Windows.Forms.DialogResult =
                    If(ownerWnd IsNot Nothing, selector.ShowDialog(ownerWnd), selector.ShowDialog())
                If dialogResult <> System.Windows.Forms.DialogResult.OK Then
                    cancelled = True
                    Return emptyResult
                End If

                For Each selectedModel As ModelConfig In selector.SelectedModels
                    If Not System.String.IsNullOrWhiteSpace(selectedModel.Model) Then emptyResult.Add(selectedModel.Model)
                Next
                SavePersistedTranslationDictionarySegmentSelections(available, emptyResult)
            End Using
            Return emptyResult
        End Function

        Public Shared Function InterpolateTranslationTemplateAtRuntime(
            ByVal context As ISharedContext,
            ByVal template As System.String,
            ByVal targetLanguage As System.String,
            ByVal selectedSegmentKeys As System.Collections.Generic.HashSet(Of System.String),
            ByVal interpolator As System.Func(Of System.String, System.String)) As System.String

            If interpolator Is Nothing Then Throw New System.ArgumentNullException(NameOf(interpolator))
            If template Is Nothing Then Return interpolator(template)

            Const dictionarySentinel As System.String = "@@RI_TRANSLATION_DICTIONARY_4F2C0F67@@"
            If Not System.Text.RegularExpressions.Regex.IsMatch(template, "\{Dictionary\}",
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase) Then
                Return interpolator(template)
            End If

            Dim preparedTemplate As System.String = System.Text.RegularExpressions.Regex.Replace(
                template, "\{Dictionary\}", dictionarySentinel,
                System.Text.RegularExpressions.RegexOptions.IgnoreCase)
            Dim resolvedPrompt As System.String = interpolator(preparedTemplate)
            Dim dictionaryText As System.String = GetTranslationDictionaryText(context, targetLanguage, selectedSegmentKeys)
            Return resolvedPrompt.Replace(dictionarySentinel, dictionaryText)
        End Function

        Public Shared Function BuildInteractiveTranslationPrompt(
            ByVal context As ISharedContext,
            ByVal template As System.String,
            ByVal title As System.String,
            ByVal targetLanguage As System.String,
            ByVal interpolator As System.Func(Of System.String, System.String),
            ByRef cancelled As System.Boolean) As System.String
            Return BuildInteractiveTranslationPrompt(context, template, title, targetLanguage, interpolator, cancelled, choosePreferences:=False)
        End Function

        Public Shared Function BuildInteractiveTranslationPrompt(
            ByVal context As ISharedContext,
            ByVal template As System.String,
            ByVal title As System.String,
            ByVal targetLanguage As System.String,
            ByVal interpolator As System.Func(Of System.String, System.String),
            ByRef cancelled As System.Boolean, ByVal choosePreferences As System.Boolean) As System.String

            cancelled = False
            Dim selected As System.Collections.Generic.HashSet(Of System.String) =
                ResolveInteractiveTranslationDictionarySegments(context, title, targetLanguage, cancelled)
            If cancelled Then Return System.String.Empty
            Dim optionsText = If(choosePreferences, ChooseTranslationOptions(context, title, cancelled), System.String.Empty)
            If cancelled Then Return System.String.Empty
            Return InterpolateTranslationTemplateAtRuntime(context, template, targetLanguage, selected, interpolator) & optionsText
        End Function

        Private Shared Function FilterTranslationDictionary(ByVal rawDictionary As System.String,
                                                             ByVal targetLanguage As System.String,
                                                             ByVal selectedSegmentKeys As System.Collections.Generic.HashSet(Of System.String)) As System.String
            If System.String.IsNullOrWhiteSpace(rawDictionary) Then Return System.String.Empty
            Dim document As TranslationDictionaryDocument = ParseTranslationDictionaryDocument(rawDictionary, targetLanguage)
            Dim output As New System.Text.StringBuilder()
            If Not System.String.IsNullOrWhiteSpace(document.GlobalContent) Then output.Append(document.GlobalContent.Trim())

            For Each segment As TranslationDictionarySegment In document.Segments
                Dim include As System.Boolean = False
                If segment.IsLanguageCommon Then
                    include = LanguageNamesMatch(segment.TargetLanguage, targetLanguage)
                ElseIf System.String.IsNullOrWhiteSpace(segment.TargetLanguage) Then
                    include = selectedSegmentKeys IsNot Nothing AndAlso selectedSegmentKeys.Contains(segment.Header)
                ElseIf LanguageNamesMatch(segment.TargetLanguage, targetLanguage) Then
                    include = selectedSegmentKeys IsNot Nothing AndAlso selectedSegmentKeys.Contains(segment.Header)
                End If
                If Not include Then Continue For
                If output.Length > 0 Then output.Append(vbCrLf & vbCrLf)
                If Not System.String.IsNullOrWhiteSpace(segment.Content) Then output.Append(segment.Content.Trim())
            Next
            Return output.ToString().Trim()
        End Function

        Private Shared Function ParseTranslationDictionaryDocument(ByVal rawDictionary As System.String,
                                                                    ByVal targetLanguage As System.String) As TranslationDictionaryDocument
            Dim result As New TranslationDictionaryDocument()
            If System.String.IsNullOrWhiteSpace(rawDictionary) Then Return result
            Dim normalized As System.String = rawDictionary.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
            Dim lines As System.String() = normalized.Split(New System.String() {vbLf}, System.StringSplitOptions.None)
            Dim headerRegex As New System.Text.RegularExpressions.Regex("^\s*\[([^\]\r\n]+)\]\s*$",
                System.Text.RegularExpressions.RegexOptions.CultureInvariant)

            Dim globalBuilder As New System.Text.StringBuilder()
            Dim current As TranslationDictionarySegment = Nothing
            Dim currentBuilder As System.Text.StringBuilder = Nothing

            For Each line As System.String In lines
                Dim m As System.Text.RegularExpressions.Match = headerRegex.Match(line)
                If m.Success Then
                    If current IsNot Nothing Then current.Content = currentBuilder.ToString().Trim()
                    Dim header As System.String = m.Groups(1).Value.Trim()
                    Dim language As System.String = System.String.Empty
                    Dim name As System.String = header
                    Dim languageCommon As System.Boolean = False
                    Dim colon As System.Int32 = header.IndexOf(":"c)
                    If colon > 0 Then
                        language = header.Substring(0, colon).Trim()
                        name = header.Substring(colon + 1).Trim()
                    Else
                        ' A bare [Language] header is the common block for that target language.
                        ' Optional selectable segments use the explicit [Language:Segment] syntax.
                        language = header
                        name = header
                        languageCommon = True
                    End If
                    current = New TranslationDictionarySegment() With {
                        .Header = header,
                        .TargetLanguage = language,
                        .Name = name,
                        .Content = System.String.Empty,
                        .IsLanguageCommon = languageCommon
                    }
                    result.Segments.Add(current)
                    currentBuilder = New System.Text.StringBuilder()
                ElseIf current Is Nothing Then
                    If globalBuilder.Length > 0 Then globalBuilder.Append(vbCrLf)
                    globalBuilder.Append(line)
                Else
                    If currentBuilder.Length > 0 Then currentBuilder.Append(vbCrLf)
                    currentBuilder.Append(line)
                End If
            Next
            If current IsNot Nothing Then current.Content = currentBuilder.ToString().Trim()
            result.GlobalContent = globalBuilder.ToString().Trim()
            Return result
        End Function

        Private Shared Function LanguageNamesMatch(ByVal left As System.String, ByVal right As System.String) As System.Boolean
            Return Not System.String.IsNullOrWhiteSpace(left) AndAlso
                   Not System.String.IsNullOrWhiteSpace(right) AndAlso
                   System.String.Equals(left.Trim(), right.Trim(), System.StringComparison.OrdinalIgnoreCase)
        End Function

        Public Shared Function PromptForTargetLanguage(ByVal prompt As String,
                                                       ByVal header As String,
                                                       ByVal defaultLanguage As String,
                                                       ByVal context As ISharedContext) As String
            Dim inputParams() As InputParameter = {
                New InputParameter("", If(defaultLanguage, ""))
            }

            Dim confirmed As Boolean = ShowCustomVariableInputForm(
                prompt,
                header,
                inputParams,
                "Edit User Dictionary",
                Sub()
                    EditUserDictionaryFile(context)
                End Sub,
                False)

            If Not confirmed Then Return ""

            Return If(System.Convert.ToString(inputParams(0).Value), "").Trim()
        End Function

        Public Shared Sub EditUserDictionaryFile(ByVal context As ISharedContext)
            Dim filePath As String = EnsureUserDictionaryFileExists(context)
            If String.IsNullOrWhiteSpace(filePath) Then Return

            ShowTextFileEditor(filePath, "Edit user dictionary: " & filePath, False, context)
        End Sub

        Private Shared Function EnsureUserDictionaryFileExists(ByVal context As ISharedContext) As String
            Dim filePath As String = GetDictionaryFilePath(context, True)

            If String.IsNullOrWhiteSpace(filePath) Then
                ShowCustomMessageBox("No user dictionary file is configured.")
                Return ""
            End If

            Try
                filePath = Path.GetFullPath(filePath)

                Dim directoryPath As String = Path.GetDirectoryName(filePath)
                If String.IsNullOrWhiteSpace(directoryPath) Then
                    ShowCustomMessageBox("Invalid user dictionary file path:" & vbCrLf & filePath)
                    Return ""
                End If

                If Not Directory.Exists(directoryPath) Then
                    Directory.CreateDirectory(directoryPath)
                End If

                If Not File.Exists(filePath) Then
                    Dim initialContent As String =
                        "; Red Ink translation dictionary" & vbCrLf &
                        ";" & vbCrLf &
                        "; STRUCTURE:" & vbCrLf &
                        "; 1. Text before the first [Language] header is GLOBAL and is used for every target language." & vbCrLf &
                        "; 2. [Language] starts the common block for that target language. It is always used when that language is selected." & vbCrLf &
                        "; 3. [Language:Segment] starts an OPTIONAL segment for that target language." & vbCrLf &
                        ";    If DictionarySegmentPrompt=True, normal interactive translations let the user select one or more such segments." & vbCrLf &
                        "; 4. The Translator widget has its own persistent segment selection, independent of DictionarySegmentPrompt." & vbCrLf &
                        "; 5. AutoPilot/agentic use never opens a dialog; optional segments are used only when explicitly selected by the agent/tool call." & vbCrLf &
                        "; 6. Segment choices are remembered per language for the next interactive prompt/widget use." & vbCrLf &
                        ";" & vbCrLf &
                        "; EXAMPLE:" & vbCrLf &
                        "; Global instruction: preserve product names unless explicitly translated below." & vbCrLf &
                        ";" & vbCrLf &
                        "; [German]" & vbCrLf &
                        "; From English to German use: ""personal data"" -> ""Personendaten""" & vbCrLf &
                        ";" & vbCrLf &
                        "; [German:Hochdeutsch]" & vbCrLf &
                        "; Sidewalk -> Bürgersteig" & vbCrLf &
                        ";" & vbCrLf &
                        "; [German:Schweizer Hochdeutsch]" & vbCrLf &
                        "; Sidewalk -> Trottoir" & vbCrLf &
                        ";" & vbCrLf &
                        "; [French]" & vbCrLf &
                        "; From English to French use: ""personal data"" -> ""données personnelles""" & vbCrLf &
                        ";" & vbCrLf &
                        "; Lines beginning with ';' are comments and are ignored." & vbCrLf & vbCrLf

                    File.WriteAllText(filePath, initialContent, New System.Text.UTF8Encoding(True))
                End If

                Return filePath
            Catch ex As Exception
                ShowCustomMessageBox("Could not create the user dictionary file:" & vbCrLf & ex.Message)
                Return ""
            End Try
        End Function

        Private Shared Function ReadTranslationDictionaryFile(ByVal filePath As String) As String
            If String.IsNullOrWhiteSpace(filePath) OrElse Not File.Exists(filePath) Then Return ""

            Dim content As String = ReadTextFile(filePath, False)
            If String.IsNullOrWhiteSpace(content) Then Return ""

            Dim normalized As String = content.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
            Dim sb As New System.Text.StringBuilder()

            For Each line As String In normalized.Split(New String() {vbLf}, StringSplitOptions.None)
                If line.TrimStart().StartsWith(";", StringComparison.Ordinal) Then
                    Continue For
                End If

                If sb.Length > 0 Then
                    sb.Append(vbCrLf)
                End If

                sb.Append(line)
            Next

            Return sb.ToString().Trim()
        End Function


        ''' <summary>
        ''' Expands environment variables and selected placeholder tokens in <paramref name="filePath"/>,
        ''' normalizes the resulting path, and returns its full path.
        ''' </summary>
        ''' <param name="filePath">Path that may contain environment variables (e.g., <c>%APPDATA%</c>).</param>
        ''' <returns>The expanded full path, or an empty string on failure.</returns>
        Public Shared Function ExpandEnvironmentVariables(ByVal filePath As String) As String
            ' Handle null/empty input early
            If String.IsNullOrWhiteSpace(filePath) Then Return ""

            ' Trim whitespace from input before processing
            filePath = filePath.Trim()

            ' Start with the input path
            Dim expandedPath As String = Environment.ExpandEnvironmentVariables(filePath)

            Try

                ' Remove any preceding and trailing quotation marks
                expandedPath = expandedPath.Trim(""""c)

                ' Expand known variables using Environment.GetEnvironmentVariable and ensure proper path format
                If expandedPath.IndexOf("%APPDATA%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%APPDATA%", Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData)), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%LOCALAPPDATA%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%LOCALAPPDATA%", Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%PROGRAMDATA%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%PROGRAMDATA%", Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%USERPROFILE%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%USERPROFILE%", Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%WINDIR%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%WINDIR%", Path.Combine(Environment.GetEnvironmentVariable("WINDIR")), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%TEMP%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%TEMP%", Path.Combine(Path.GetTempPath()), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%HOMEPATH%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%HOMEPATH%", Path.Combine(Environment.GetEnvironmentVariable("HOMEPATH")), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%APPSTARTUPPATH%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%APPSTARTUPPATH%", Path.Combine(System.Windows.Forms.Application.StartupPath), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%DESKTOP%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%DESKTOP%", Environment.GetFolderPath(Environment.SpecialFolder.Desktop), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%DOCUMENTS%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%DOCUMENTS%", Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%MYDOCUMENTS%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%MYDOCUMENTS%", Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%DOWNLOADS%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%DOWNLOADS%", Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads"), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%PROGRAMFILES%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%PROGRAMFILES%", Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), RegexOptions.IgnoreCase)
                End If
                If expandedPath.IndexOf("%COMMONDOCUMENTS%", System.StringComparison.OrdinalIgnoreCase) >= 0 Then
                    expandedPath = Regex.Replace(expandedPath, "%COMMONDOCUMENTS%", Environment.GetFolderPath(Environment.SpecialFolder.CommonDocuments), RegexOptions.IgnoreCase)
                End If

                ' Clean up any potential double backslashes (but preserve UNC paths)
                If Not expandedPath.StartsWith("\\") Then
                    expandedPath = Regex.Replace(expandedPath, "\\{2,}", "\")
                End If

                ' Only normalize with GetFullPath if the path is already absolute.
                ' Relative paths should remain relative - the caller knows the correct base directory.
                If String.IsNullOrEmpty(expandedPath) Then
                    Return ""
                ElseIf Path.IsPathRooted(expandedPath) Then
                    Return Path.GetFullPath(expandedPath).Trim()
                Else
                    Return expandedPath.Trim()
                End If

            Catch ex As System.Exception
                ' Preserve the legacy failure result, but record why a non-empty path became empty.
                WritePathResolutionDiagnostic("path_expansion_failed",
                                              "inputLength=" & filePath.Length.ToString(System.Globalization.CultureInfo.InvariantCulture), ex)
                Return ""
            End Try

        End Function


        ' Path-resolution diagnostics are intentionally independent of the configured INI source.
        ' Never include configuration content, source URLs, or resolved paths in these records.
        Private Shared ReadOnly _pathResolutionDiagnosticsSync As New System.Object()

        Friend Shared Sub WritePathResolutionDiagnostic(ByVal stage As System.String,
                                                       Optional ByVal details As System.String = Nothing,
                                                       Optional ByVal failure As System.Exception = Nothing)
            Try
                Dim diagnosticRoot As System.String = System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData)
                If System.String.IsNullOrWhiteSpace(diagnosticRoot) Then diagnosticRoot = System.IO.Path.GetTempPath()
                Dim diagnosticDirectory As System.String = System.IO.Path.Combine(diagnosticRoot, "RedInk")
                System.IO.Directory.CreateDirectory(diagnosticDirectory)
                Dim diagnosticFile As System.String = System.IO.Path.Combine(diagnosticDirectory, "RI_ConfigurationPath.log")

                Dim callerNames As New System.Collections.Generic.List(Of System.String)()
                Dim callFrames As System.Diagnostics.StackFrame() = New System.Diagnostics.StackTrace(1, False).GetFrames()
                If callFrames IsNot Nothing Then
                    For Each frame As System.Diagnostics.StackFrame In callFrames
                        Dim method As System.Reflection.MethodBase = frame.GetMethod()
                        If method Is Nothing Then Continue For
                        Dim typeName As System.String = If(method.DeclaringType Is Nothing, "unknown", method.DeclaringType.FullName)
                        callerNames.Add(typeName & "." & method.Name)
                        If callerNames.Count >= 12 Then Exit For
                    Next
                End If

                Dim failureType As System.String = If(failure Is Nothing, "none", failure.GetType().FullName)
                Dim argumentError As System.ArgumentException = TryCast(failure, System.ArgumentException)
                Dim parameterName As System.String = If(argumentError Is Nothing, "", If(argumentError.ParamName, ""))
                Dim processName As System.String = System.Diagnostics.Process.GetCurrentProcess().ProcessName
                Dim diagnosticLine As System.String =
                    "utc=" & System.DateTime.UtcNow.ToString("O", System.Globalization.CultureInfo.InvariantCulture) &
                    ";process=" & processName &
                    ";thread=" & System.Threading.Thread.CurrentThread.ManagedThreadId.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    ";stage=" & If(stage, "") &
                    ";details=" & If(details, "") &
                    ";errorType=" & failureType &
                    ";errorParameter=" & parameterName &
                    ";hasWINDIR=" & (Not System.String.IsNullOrWhiteSpace(System.Environment.GetEnvironmentVariable("WINDIR"))).ToString() &
                    ";hasHOMEPATH=" & (Not System.String.IsNullOrWhiteSpace(System.Environment.GetEnvironmentVariable("HOMEPATH"))).ToString() &
                    ";hasAPPDATA=" & (Not System.String.IsNullOrWhiteSpace(System.Environment.GetEnvironmentVariable("APPDATA"))).ToString() &
                    ";callers=" & System.String.Join(" <- ", callerNames)

                SyncLock _pathResolutionDiagnosticsSync
                    If System.IO.File.Exists(diagnosticFile) AndAlso
                       New System.IO.FileInfo(diagnosticFile).Length > 524288L Then
                        Dim previousFile As System.String = diagnosticFile & ".previous"
                        If System.IO.File.Exists(previousFile) Then System.IO.File.Delete(previousFile)
                        System.IO.File.Move(diagnosticFile, previousFile)
                    End If
                    System.IO.File.AppendAllText(diagnosticFile, diagnosticLine & System.Environment.NewLine, New System.Text.UTF8Encoding(False))
                End SyncLock
            Catch
                ' Diagnostics must never create a new initialization failure.
            End Try
        End Sub


        ''' <summary>
        ''' Decodes a Base64 string to bytes, normalizing whitespace and URL-safe Base64 variants.
        ''' </summary>
        ''' <param name="base64String">Input Base64 (may contain whitespace/newlines and may be URL-safe).</param>
        ''' <returns>Decoded bytes, or <c>Nothing</c> on failure.</returns>
        Public Shared Function DecodeBase64(ByVal base64String As String) As Byte()
            Try
                ' Normalize the input: remove whitespaces and line breaks
                base64String = base64String.Replace(vbCrLf, "").Replace(vbLf, "").Replace(vbCr, "").Replace(" ", "")

                ' Convert URL-safe Base64 to standard Base64 if input is URL-safe
                base64String = base64String.Replace("-", "+").Replace("_", "/")

                ' Add padding
                While (base64String.Length Mod 4) <> 0
                    base64String &= "="
                End While

                ' Decode the Base64 string
                Return System.Convert.FromBase64String(base64String)
            Catch ex As System.Exception
                ' Return Nothing on failure
                Return Nothing
            End Try
        End Function

        ''' <summary>
        ''' Decodes an XOR-encoded and Base64-encoded string using <paramref name="pTerm"/> as the XOR key material.
        ''' </summary>
        ''' <param name="encodedText">The Base64 input text (whitespace/newlines are removed before decoding).</param>
        ''' <param name="pTerm">XOR key term used for decoding.</param>
        ''' <returns>Decoded text, or the literal string <c>"Error: Invalid Base64 input"</c> if Base64 decoding fails.</returns>
        Public Shared Function DecodeString(ByVal encodedText As String, ByVal pTerm As String) As String
            encodedText = If(encodedText, "")
            pTerm = If(pTerm, "")

            If String.IsNullOrEmpty(pTerm) Then
                Return "Error: Missing CodeBasis"
            End If

            encodedText = encodedText.Replace("\n", "")
            encodedText = encodedText.Replace(vbCr, "").Replace(vbLf, "")
            encodedText = encodedText.Replace(" ", "")

            ' Serve previously decrypted values from cache to avoid re-running the expensive
            ' PBKDF2 key derivation for identical (ciphertext, CodeBasis) pairs.
            Dim cacheKey As String = encodedText & vbNullChar & pTerm
            Dim cachedResult As String = Nothing
            If _decodeStringCache.TryGetValue(cacheKey, cachedResult) Then
                Return cachedResult
            End If

            ' Auto-detect a strong (AES-256) value by its marker prefix and decrypt accordingly.
            ' Legacy XOR values are pure Base64 and can never start with this marker.
            If encodedText.StartsWith(StrongApiKeyMarker, StringComparison.Ordinal) Then
                Dim strongResult As String = DecodeStringStrong(encodedText.Substring(StrongApiKeyMarker.Length), pTerm)
                ' Only cache successful results so a transient error does not get pinned.
                If Not strongResult.StartsWith("Error:", StringComparison.Ordinal) Then
                    _decodeStringCache(cacheKey) = strongResult
                End If
                Return strongResult
            End If

            Dim encryptedBytes As Byte() = DecodeBase64(encodedText)
            If encryptedBytes Is Nothing Then
                Return "Error: Invalid Base64 input"
            End If

            Dim pTermBytes() As Byte = System.Text.Encoding.UTF8.GetBytes(pTerm)
            If pTermBytes.Length = 0 Then
                Return "Error: Missing CodeBasis"
            End If

            Dim decryptedBytes(encryptedBytes.Length - 1) As Byte

            For i As Integer = 0 To encryptedBytes.Length - 1
                decryptedBytes(i) = encryptedBytes(i) Xor pTermBytes(i Mod pTermBytes.Length)
            Next

            Dim xorResult As String
            Try
                xorResult = System.Text.Encoding.UTF8.GetString(decryptedBytes)
            Catch
                xorResult = System.Text.Encoding.ASCII.GetString(decryptedBytes)
            End Try

            _decodeStringCache(cacheKey) = xorResult
            Return xorResult
        End Function



        ''' <summary>
        ''' Marker prefix that identifies a strong (AES-256) encrypted API key. Legacy XOR values are pure
        ''' Base64 and can never begin with this marker, so it enables transparent auto-detection on decode.
        ''' </summary>
        Private Shared ReadOnly StrongApiKeyMarker As String = "$RIK1$"

        ''' <summary>
        ''' Memoization cache for decrypted values. Keyed by encoded input + key term so the
        ''' expensive PBKDF2 (100k iterations) in <see cref="DecodeStringStrong"/> runs only once
        ''' per distinct (ciphertext, CodeBasis) pair. This dramatically speeds up building the
        ''' model list (e.g. when opening the local chat) where many encrypted keys are decoded.
        ''' </summary>
        Private Shared ReadOnly _decodeStringCache As New System.Collections.Concurrent.ConcurrentDictionary(Of String, String)(StringComparer.Ordinal)

        ''' <summary>
        ''' Encodes <paramref name="inputText"/> using <paramref name="pTerm"/>. By default uses the legacy XOR scheme
        ''' (Base64). When <paramref name="useStrong"/> is True, uses AES-256 (marker-prefixed). The return value is a
        ''' single string that is stored in the configuration file the same way for both schemes.
        ''' </summary>
        ''' <param name="inputText">Plain text to encode.</param>
        ''' <param name="pTerm">Key term used for encoding (XOR term or strong-encryption CodeBasis).</param>
        ''' <param name="useStrong">When True, produces a strong AES-256 token instead of legacy XOR.</param>
        ''' <returns>Encoded output, or a string starting with "Error: " on strong-encryption failure.</returns>
        Public Shared Function CodeString(ByVal inputText As String, ByVal pTerm As String, Optional ByVal useStrong As Boolean = True) As String
            If useStrong Then
                Dim strongBody As String = CodeStringStrong(inputText, pTerm)
                If strongBody.StartsWith("Error:", StringComparison.Ordinal) Then
                    Return strongBody
                End If
                Return StrongApiKeyMarker & strongBody
            End If

            Dim inputBytes() As Byte = System.Text.Encoding.UTF8.GetBytes(inputText)
            Dim pTermBytes() As Byte = System.Text.Encoding.UTF8.GetBytes(pTerm)
            Dim encryptedBytes(inputBytes.Length - 1) As Byte

            Dim inputLength As Integer = inputBytes.Length
            Dim pTermLength As Integer = pTermBytes.Length

            ' Encrypt each byte with XOR operation
            For i As Integer = 0 To inputBytes.Length - 1
                encryptedBytes(i) = inputBytes(i) Xor pTermBytes(i Mod pTermLength)
            Next

            ' Convert encrypted bytes to Base64
            Return System.Convert.ToBase64String(encryptedBytes)
        End Function

        ''' <summary>
        ''' Strong encryptor: AES-256-CBC with a PBKDF2(SHA-256)-derived key, authenticated with HMAC-SHA256
        ''' (Encrypt-then-MAC). Returns the Base64 body (without marker), or "Error: ..." on failure (never throws).
        ''' </summary>
        Private Shared Function CodeStringStrong(ByVal inputText As String, ByVal pTerm As String) As String
            If inputText Is Nothing Then inputText = ""
            If String.IsNullOrEmpty(pTerm) Then Return "Error: Missing CodeBasis"

            Try
                Const iterations As Integer = 100000
                Dim salt(15) As Byte
                Dim iv(15) As Byte
                Using rng As System.Security.Cryptography.RandomNumberGenerator = System.Security.Cryptography.RandomNumberGenerator.Create()
                    rng.GetBytes(salt)
                    rng.GetBytes(iv)
                End Using

                Dim aesKey() As Byte
                Dim macKey() As Byte
                Using kdf As New System.Security.Cryptography.Rfc2898DeriveBytes(pTerm, salt, iterations, System.Security.Cryptography.HashAlgorithmName.SHA256)
                    aesKey = kdf.GetBytes(32)
                    macKey = kdf.GetBytes(32)
                End Using

                Dim cipher() As Byte
                Using aes As System.Security.Cryptography.Aes = System.Security.Cryptography.Aes.Create()
                    aes.KeySize = 256
                    aes.Mode = System.Security.Cryptography.CipherMode.CBC
                    aes.Padding = System.Security.Cryptography.PaddingMode.PKCS7
                    aes.Key = aesKey
                    aes.IV = iv
                    Dim plain() As Byte = System.Text.Encoding.UTF8.GetBytes(inputText)
                    Using enc As System.Security.Cryptography.ICryptoTransform = aes.CreateEncryptor()
                        cipher = enc.TransformFinalBlock(plain, 0, plain.Length)
                    End Using
                End Using

                Dim authData() As Byte = StrongConcatBytes(salt, iv, cipher)
                Dim tag() As Byte
                Using hmac As New System.Security.Cryptography.HMACSHA256(macKey)
                    tag = hmac.ComputeHash(authData)
                End Using

                Return System.Convert.ToBase64String(StrongConcatBytes(authData, tag))
            Catch
                Return "Error: Strong encryption failed"
            End Try
        End Function

        ''' <summary>
        ''' Strong decryptor: verifies HMAC-SHA256 and decrypts a body produced by <see cref="CodeStringStrong"/>.
        ''' Receives the Base64 body with the marker already stripped. Returns plaintext, or "Error: ..." (never throws).
        ''' </summary>
        Private Shared Function DecodeStringStrong(ByVal body As String, ByVal pTerm As String) As String
            If String.IsNullOrEmpty(pTerm) Then Return "Error: Missing CodeBasis"

            Dim blob() As Byte = DecodeBase64(body)
            If blob Is Nothing Then Return "Error: Invalid Base64 input"

            Const iterations As Integer = 100000
            Const saltLen As Integer = 16
            Const ivLen As Integer = 16
            Const tagLen As Integer = 32

            If blob.Length < saltLen + ivLen + 16 + tagLen Then Return "Error: Invalid strong-encrypted input"

            Dim salt(saltLen - 1) As Byte
            Dim iv(ivLen - 1) As Byte
            System.Array.Copy(blob, 0, salt, 0, saltLen)
            System.Array.Copy(blob, saltLen, iv, 0, ivLen)

            Dim cipherLen As Integer = blob.Length - saltLen - ivLen - tagLen
            Dim cipher(cipherLen - 1) As Byte
            System.Array.Copy(blob, saltLen + ivLen, cipher, 0, cipherLen)

            Dim tag(tagLen - 1) As Byte
            System.Array.Copy(blob, blob.Length - tagLen, tag, 0, tagLen)

            Dim aesKey() As Byte
            Dim macKey() As Byte
            Using kdf As New System.Security.Cryptography.Rfc2898DeriveBytes(pTerm, salt, iterations, System.Security.Cryptography.HashAlgorithmName.SHA256)
                aesKey = kdf.GetBytes(32)
                macKey = kdf.GetBytes(32)
            End Using

            Dim authLen As Integer = blob.Length - tagLen
            Dim authData(authLen - 1) As Byte
            System.Array.Copy(blob, 0, authData, 0, authLen)

            Dim expected() As Byte
            Using hmac As New System.Security.Cryptography.HMACSHA256(macKey)
                expected = hmac.ComputeHash(authData)
            End Using

            If Not StrongFixedTimeEquals(expected, tag) Then
                Return "Error: Authentication failed (wrong CodeBasis or tampered key)"
            End If

            Try
                Using aes As System.Security.Cryptography.Aes = System.Security.Cryptography.Aes.Create()
                    aes.KeySize = 256
                    aes.Mode = System.Security.Cryptography.CipherMode.CBC
                    aes.Padding = System.Security.Cryptography.PaddingMode.PKCS7
                    aes.Key = aesKey
                    aes.IV = iv
                    Using dec As System.Security.Cryptography.ICryptoTransform = aes.CreateDecryptor()
                        Dim plain() As Byte = dec.TransformFinalBlock(cipher, 0, cipher.Length)
                        Return System.Text.Encoding.UTF8.GetString(plain)
                    End Using
                End Using
            Catch
                Return "Error: Decryption failed"
            End Try
        End Function

        ''' <summary>Concatenates the supplied byte arrays into a single array.</summary>
        Private Shared Function StrongConcatBytes(ParamArray arrays As Byte()()) As Byte()
            Dim total As Integer = 0
            For Each a As Byte() In arrays
                total += a.Length
            Next
            Dim result(total - 1) As Byte
            Dim offset As Integer = 0
            For Each a As Byte() In arrays
                System.Array.Copy(a, 0, result, offset, a.Length)
                offset += a.Length
            Next
            Return result
        End Function

        ''' <summary>Constant-time comparison of two byte arrays to avoid timing side-channels on the HMAC tag.</summary>
        Private Shared Function StrongFixedTimeEquals(a As Byte(), b As Byte()) As Boolean
            If a Is Nothing OrElse b Is Nothing OrElse a.Length <> b.Length Then Return False
            Dim diff As Integer = 0
            For i As Integer = 0 To a.Length - 1
                diff = diff Or (a(i) Xor b(i))
            Next
            Return diff = 0
        End Function

        ''' <summary>
        ''' Retrieves the computer's domain/workgroup name via WMI (<c>Win32_ComputerSystem.Domain</c>).
        ''' </summary>
        Public Shared Function GetDomain() As String
            Try
                ' Initialize a WMI query to get the Domain property from Win32_ComputerSystem
                Dim searcher As New ManagementObjectSearcher("SELECT Domain FROM Win32_ComputerSystem")
                Dim strDomain As String = String.Empty

                ' Execute the query and retrieve the result
                For Each queryObj As ManagementObject In searcher.Get()
                    If queryObj("Domain") IsNot Nothing Then
                        strDomain = queryObj("Domain").ToString()
                    End If
                Next

                ' If the domain is not retrieved, return an appropriate message
                If String.IsNullOrEmpty(strDomain) Then
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox($"Error in GetDomain - unable to determine the domain name or workgroup.", "Error")
                    strDomain = ""
                End If

                Return strDomain
            Catch ex As System.Exception
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox($"Error in GetDomain - Error retrieving domain or workgroup: {ex.Message}", "Error")
                Return String.Empty
            End Try
        End Function

        ''' <summary>
        ''' Returns <c>True</c> when <c>alloweddomains</c> is configured and the current domain/workgroup name
        ''' (from <see cref="GetDomain"/>) is not contained in that list.
        ''' </summary>
        ''' <returns><c>True</c> if the current domain/workgroup is not allowed; otherwise <c>False</c>.</returns>
        Public Shared Function WrongDomain() As Boolean

            Dim strDomain As String = GetDomain() ' Current domain of the computer
            Dim domainList() As String
            Dim domainFound As Boolean = False

            If Not String.IsNullOrEmpty(alloweddomains) Then
                ' Convert the list of allowed domains into an array
                domainList = alloweddomains.Split(","c)

                ' Check if the current domain is in the allowed list
                For Each domain In domainList
                    If strDomain.Equals(domain.Trim(), StringComparison.OrdinalIgnoreCase) Then
                        domainFound = True
                        Exit For
                    End If
                Next

                ' If the domain is not in the list of allowed domains
                If Not domainFound Then
                    ShowCustomMessageBox($"This copy of {AN} may not be executed in this network environment (which is '{strDomain}'). The domain has to be added to the code by your administrator.")
                    Return True
                Else
                    Return False
                End If
            Else
                Return False
            End If
        End Function


        ''' <summary>
        ''' Uppercases the first character of a string (culture-invariant) and leaves the rest unchanged.
        ''' </summary>
        Public Shared Function StartWithUpcase(value As String) As String
            If String.IsNullOrEmpty(value) Then Return If(value, "")

            Dim first As Char = value(0)
            Dim upperFirst As Char = Char.ToUpperInvariant(first)

            If value.Length = 1 Then
                Return upperFirst.ToString()
            End If

            If upperFirst = first Then
                Return value
            End If

            Return upperFirst & value.Substring(1)
        End Function

        ''' <summary>
        ''' Checks whether an ImageGeneration special task model is configured and available.
        ''' Probes the alternate model file without permanently switching the active model.
        ''' </summary>
        ''' <param name="context">Shared context containing model and API configuration.</param>
        ''' <param name="hasObjectCall">
        ''' Output: <c>True</c> if the ImageGeneration model also has an APICall_Object configured,
        ''' indicating it supports file/image input (e.g. for image editing).
        ''' </param>
        ''' <returns><c>True</c> if an ImageGeneration model is available; otherwise <c>False</c>.</returns>
        Public Shared Function IsImageGenerationAvailable(context As SharedContext.ISharedContext,
                                                          Optional ByRef hasObjectCall As Boolean = False) As Boolean
            hasObjectCall = False
            If context Is Nothing Then Return False
            If String.IsNullOrWhiteSpace(context.INI_AlternateModelPath) Then Return False

            Dim scope = CaptureModelConfigScope(context)
            Dim available As Boolean = False

            Try
                available = GetSpecialTaskModel(context, context.INI_AlternateModelPath, "ImageGeneration")
                If available Then
                    hasObjectCall = Not String.IsNullOrWhiteSpace(context.INI_APICall_Object_2)
                End If
            Catch
            Finally
                RestoreModelConfigScope(context, scope)
            End Try

            Return available
        End Function


        ''' <summary>
        ''' Checks whether a WebGrounding special task model is configured and available.
        ''' Probes the alternate model file without permanently switching the active model.
        ''' </summary>
        ''' <param name="context">Shared context containing model and API configuration.</param>
        ''' <returns><c>True</c> if a WebGrounding model is available; otherwise <c>False</c>.</returns>
        Public Shared Function IsWebGroundingAvailable(context As SharedContext.ISharedContext) As Boolean
            If context Is Nothing Then Return False
            If String.IsNullOrWhiteSpace(context.INI_AlternateModelPath) Then Return False

            Dim scope = CaptureModelConfigScope(context)
            Dim available As Boolean = False

            Try
                available = GetSpecialTaskModel(context, context.INI_AlternateModelPath, "WebGrounding")
            Catch
            Finally
                RestoreModelConfigScope(context, scope)
            End Try

            Return available
        End Function

        ''' <summary>
        ''' Checks whether a DeepResearch special task model is configured and available.
        ''' Probes the alternate model file without permanently switching the active model.
        ''' </summary>
        ''' <param name="context">Shared context containing model and API configuration.</param>
        ''' <returns><c>True</c> if a DeepResearch model is available; otherwise <c>False</c>.</returns>
        Public Shared Function IsDeepResearchAvailable(context As SharedContext.ISharedContext) As Boolean
            If context Is Nothing Then Return False
            If String.IsNullOrWhiteSpace(context.INI_AlternateModelPath) Then Return False

            Dim scope = CaptureModelConfigScope(context)
            Dim available As Boolean = False

            Try
                available = GetSpecialTaskModel(context, context.INI_AlternateModelPath, "DeepResearch")
            Catch
            Finally
                RestoreModelConfigScope(context, scope)
            End Try

            Return available
        End Function

        ''' <summary>
        ''' Ensures a form is fully reachable on an active screen.
        ''' If monitors/resolution changed, the form is resized as needed and clamped into the
        ''' nearest working area so that it remains accessible.
        ''' </summary>
        ''' <param name="frm">The form to check and reposition if necessary.</param>
        Public Shared Sub EnsureVisibleOnScreen(frm As System.Windows.Forms.Form)
            If frm Is Nothing OrElse frm.IsDisposed Then Return

            Dim minWidth As Integer = 0
            Dim minHeight As Integer = 0

            If frm.MinimumSize <> System.Drawing.Size.Empty Then
                minWidth = Math.Max(0, frm.MinimumSize.Width)
                minHeight = Math.Max(0, frm.MinimumSize.Height)
            End If

            Dim newWidth As Integer = frm.Width
            Dim newHeight As Integer = frm.Height

            If newWidth <= 0 Then newWidth = Math.Max(minWidth, 200)
            If newHeight <= 0 Then newHeight = Math.Max(minHeight, 120)

            If minWidth > 0 Then newWidth = Math.Max(newWidth, minWidth)
            If minHeight > 0 Then newHeight = Math.Max(newHeight, minHeight)

            Dim targetBounds As New System.Drawing.Rectangle(frm.Left, frm.Top, newWidth, newHeight)
            Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.FromRectangle(targetBounds).WorkingArea

            If area.Width > 0 Then
                If minWidth > 0 AndAlso area.Width >= minWidth Then
                    newWidth = Math.Max(minWidth, Math.Min(newWidth, area.Width))
                Else
                    newWidth = Math.Min(newWidth, area.Width)
                End If
            End If

            If area.Height > 0 Then
                If minHeight > 0 AndAlso area.Height >= minHeight Then
                    newHeight = Math.Max(minHeight, Math.Min(newHeight, area.Height))
                Else
                    newHeight = Math.Min(newHeight, area.Height)
                End If
            End If

            Dim newLeft As Integer
            If newWidth >= area.Width Then
                newLeft = area.Left
            Else
                newLeft = Math.Min(Math.Max(frm.Left, area.Left), area.Right - newWidth)
            End If

            Dim newTop As Integer
            If newHeight >= area.Height Then
                newTop = area.Top
            Else
                newTop = Math.Min(Math.Max(frm.Top, area.Top), area.Bottom - newHeight)
            End If

            frm.SetBounds(newLeft, newTop, newWidth, newHeight)
        End Sub

        ''' <summary>
        ''' Returns the single, canonical Red Ink data root under LOCALAPPDATA.
        ''' All temporary/working data for the add-in should live below this folder so it is
        ''' in one predictable, per-user, non-roaming location instead of being spread across
        ''' TEMP and APPDATA. The folder is created if it does not exist.
        ''' </summary>
        Public Shared Function GetRedInkLocalRoot() As String
            Dim root As String = System.IO.Path.Combine(
                System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData),
                "RedInk")
            Try
                System.IO.Directory.CreateDirectory(root)
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine($"[RedInk] GetRedInkLocalRoot failed: {ex.Message}")
            End Try
            Return root
        End Function

        ''' <summary>
        ''' Returns the single, canonical WebView2 user-data folder for all long-lived WebView2
        ''' controls in the process. Sharing one folder (with identical environment options)
        ''' prevents separate instances from creating conflicting or corrupt browser profiles.
        ''' The name is versioned so a future profile-schema change can self-heal by switching
        ''' to a new subfolder instead of reusing a corrupt one.
        ''' </summary>
        Public Shared Function GetWebView2UserDataFolder() As String
            Dim folder As String = System.IO.Path.Combine(GetRedInkLocalRoot(), "WebView2", "v1")
            Try
                System.IO.Directory.CreateDirectory(folder)
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine($"[WebView2] GetWebView2UserDataFolder failed: {ex.Message}")
            End Try
            Return folder
        End Function

        ''' <summary>
        ''' Creates and returns a fresh, unique WebView2 profile folder for a short-lived
        ''' (per-call) WebView2 instance, located under the canonical Red Ink root. The caller
        ''' is responsible for deleting it when finished; any that leak are reclaimed by
        ''' <see cref="CleanupOrphanedWebView2Profiles"/>.
        ''' </summary>
        Public Shared Function CreateWebView2TransientFolder() As String
            Dim folder As String = System.IO.Path.Combine(
                GetRedInkLocalRoot(), "WebView2", "transient", System.Guid.NewGuid().ToString("N"))
            System.IO.Directory.CreateDirectory(folder)
            Return folder
        End Function

        ''' <summary>
        ''' Removes the two reusable fixed-name WebView2 legacy folders before current-session
        ''' features can claim them. Keep this synchronous and call it before WebView2 startup;
        ''' unlike unique profile folders these paths must never be deleted by a background pass.
        ''' </summary>
        Public Shared Sub CleanupReusableLegacyWebView2Folders()
            Try
                Dim tempRoot As String = System.IO.Path.GetTempPath()
                Dim reusableLegacyNames() As String = {"RedInk_JsSandbox", "RedInk_DrawioHost"}
                For Each folderName As String In reusableLegacyNames
                    Dim dir As String = System.IO.Path.Combine(tempRoot, folderName)
                    Try
                        If System.IO.Directory.Exists(dir) Then
                            System.IO.Directory.Delete(dir, True)
                        End If
                    Catch
                        ' Locked or in use; leave it for a later pass.
                    End Try
                Next
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine($"[WebView2] Reusable legacy cleanup failed: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Captures the exact unique WebView2 profile directories that already exist at the
        ''' moment startup cleanup is scheduled. Later-created session profiles are therefore
        ''' never eligible for that asynchronous cleanup pass. Reusable fixed legacy folders
        ''' (for example the Draw.io host directory) are deliberately excluded because they can
        ''' be claimed by a feature later in the same Office session.
        ''' </summary>
        Public Shared Function CaptureOrphanedWebView2ProfileCleanupCandidates() As System.Collections.Generic.List(Of String)
            Dim candidates As New System.Collections.Generic.List(Of String)()

            Try
                Dim transientRoot As String = System.IO.Path.Combine(GetRedInkLocalRoot(), "WebView2", "transient")
                If System.IO.Directory.Exists(transientRoot) Then
                    candidates.AddRange(System.IO.Directory.GetDirectories(transientRoot))
                End If
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine($"[WebView2] Transient cleanup snapshot failed: {ex.Message}")
            End Try

            Try
                Dim tempRoot As String = System.IO.Path.GetTempPath()
                Dim uniqueLegacyPatterns() As String = {"RedInkWebView2_*", "RedInk_WebView2_*"}
                For Each pattern As String In uniqueLegacyPatterns
                    candidates.AddRange(System.IO.Directory.GetDirectories(tempRoot, pattern))
                Next
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine($"[WebView2] Legacy cleanup snapshot failed: {ex.Message}")
            End Try

            Return candidates
        End Function

        ''' <summary>
        ''' Deletes only the exact WebView2 profile directories captured by
        ''' <see cref="CaptureOrphanedWebView2ProfileCleanupCandidates"/>. The method performs no
        ''' directory discovery of its own, so a background pass cannot accidentally include a
        ''' profile created after startup cleanup was scheduled.
        ''' </summary>
        Public Shared Sub CleanupOrphanedWebView2ProfileCandidates(
                candidates As System.Collections.Generic.IEnumerable(Of String))

            If candidates Is Nothing Then Return

            For Each dir As String In candidates
                If System.String.IsNullOrWhiteSpace(dir) Then Continue For
                Try
                    If System.IO.Directory.Exists(dir) Then
                        System.IO.Directory.Delete(dir, True)
                    End If
                Catch
                    ' Locked or in use; leave it for a later pass.
                End Try
            Next
        End Sub

        ''' <summary>
        ''' Deletes orphaned per-call WebView2 profile folders (from short-lived instances) as
        ''' well as legacy WebView2 folders left in TEMP by earlier versions. Folders still
        ''' locked by a running process are skipped. Safe to call at startup and shutdown.
        ''' </summary>
        Public Shared Sub CleanupOrphanedWebView2Profiles()
            ' Current transient location.
            Try
                Dim transientRoot As String = System.IO.Path.Combine(GetRedInkLocalRoot(), "WebView2", "transient")
                If System.IO.Directory.Exists(transientRoot) Then
                    For Each dir As String In System.IO.Directory.GetDirectories(transientRoot)
                        Try
                            System.IO.Directory.Delete(dir, True)
                        Catch
                            ' Still locked by a live instance; leave it for a later pass.
                        End Try
                    Next
                End If
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine($"[WebView2] Transient cleanup failed: {ex.Message}")
            End Try

            ' Legacy locations from earlier versions (TEMP).
            Try
                Dim tempRoot As String = System.IO.Path.GetTempPath()
                Dim legacyPatterns() As String = {"RedInkWebView2_*", "RedInk_WebView2_*", "RedInk_JsSandbox", "RedInk_DrawioHost"}
                For Each pattern As String In legacyPatterns
                    For Each dir As String In System.IO.Directory.GetDirectories(tempRoot, pattern)
                        Try
                            System.IO.Directory.Delete(dir, True)
                        Catch
                            ' Locked or in use; skip.
                        End Try
                    Next
                Next
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine($"[WebView2] Legacy cleanup failed: {ex.Message}")
            End Try
        End Sub

        ''' <summary>
        ''' Central log sink for WebView2 <c>ProcessFailed</c> events. Records the failure so an
        ''' intermittent WebView2 crash (which otherwise silently breaks rendering or hangs
        ''' script execution) leaves a diagnosable trace.
        ''' </summary>
        ''' <param name="source">Short identifier of the calling site (e.g. "InboxBoard", "Drawio", "JsSandbox").</param>
        ''' <param name="failedKind">The <c>ProcessFailedKind</c> value, converted to string by the caller.</param>
        ''' <param name="details">Optional additional detail (exit code, process description, etc.).</param>
        Public Shared Sub LogWebView2ProcessFailed(source As String, failedKind As String, Optional details As String = "")
            Dim message As String = $"[WebView2] ProcessFailed in {source}: {failedKind}"
            If Not String.IsNullOrWhiteSpace(details) Then
                message &= $" ({details})"
            End If
            System.Diagnostics.Debug.WriteLine(message)
        End Sub

    End Class

End Namespace

