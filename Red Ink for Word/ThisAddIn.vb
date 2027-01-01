' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.vb
' Purpose:
'   Main Word VSTO add-in entry point. Owns startup/shutdown, configuration
'   initialization, Office event wiring, deferred warm-up, and host-level services.
'
' Architecture:
'   Root partial ThisAddIn lifecycle module for the Word host. It initializes shared
'   configuration/resources and host integrations, then delegates document, tooling,
'   agent, UI, transcription, and command behavior to the other ThisAddIn.* files.
' =============================================================================
'
' 01.01.2027
'
' The compiled version of Red Ink also ...
'
' Includes DiffPlex in unchanged form; Copyright (c) 2023 Matthew Manela; licensed under the Apache-2.0 license (http://www.apache.org/licenses/LICENSE-2.0) at GitHub (https://github.com/mmanela/diffplex).
' Includes Newtonsoft.Json in unchanged form; Copyright (c) 2007 James Newton-King; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://www.newtonsoft.com/json
' Includes HtmlAgilityPack in unchanged form; Copyright (c) 2024 ZZZ Projects, Simon Mourrier,Jeff Klawiter,Stephan Grell; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://html-agility-pack.net/
' Includes BouncyCastle.Cryptography in unchanged form; Copyright (c) 2000-2026 The Legion of the Bouncy Castle Inc.; licensed under the MIT-based Bouncy Castle license (https://www.bouncycastle.org/licence.html) except for the modified Bzip2 code, which is licensed under Apache 2.0.
' Includes PdfPig in unchanged form; Copyright (c) 2024 UglyToad, EliotJones PdfPig, BobLd; licensed under the Apache 2.0 license (https://licenses.nuget.org/Apache-2.0). Based on work by the Apache Software Foundation. PDFBox and FontBox (Copyright (c) 2002-2007, www.pdfbox.org) and Adobe CMaps (Copyright 1990-2009 Adobe Systems Incorporated) use BSD-3-Clause terms. Adobe Glyph List (Copyright 1997, 1998, 2002, 2007, 2010 Adobe Systems Incorporated) and Zapf Dingbats Glyph List (Copyright 2002, 2010 Adobe Systems Incorporated). See https://github.com/UglyToad/PdfPig/blob/master/LICENSE for font terms.
' Includes MarkDig in unchanged form; Copyright (c) 2016-2026, Alexandre Mutel; licensed under the BSD 2 Clause (Simplified) license (https://licenses.nuget.org/BSD-2-Clause) at https://github.com/xoofx/markdig
' Includes NAudio and components in unchanged form; Copyright (c) 2020 Mark Heath; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/naudio/NAudio
' Includes Vosk in unchanged form; Copyright (c) 2022 Alpha Cephei Inc.; licensed under the Apache 2.0 license (https://licenses.nuget.org/Apache-2.0) at https://alphacephei.com/vosk/
' Includes Whisper.net and its runtime packages in unchanged form; Copyright (c) 2024 sandrohanea (Sandro Hanea), native whisper.cpp and ggml code Copyright (c) 2023-2026 The ggml authors; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/sandrohanea/whisper.net
' Includes Grpc.Core, Grpc.Net and Grpc.Auth in unchanged form; Copyright (c) 2015, 2019 The gRPC Authors; licensed under the Apache 2.0 license (https://licenses.nuget.org/Apache-2.0) at https://github.com/grpc/grpc
' Includes Google Cloud Speech and related API libraries including Google.Cloud.Location in unchanged form; Copyright (c) 2025, 2026 Google LLC; licensed under the Apache 2.0 license (https://licenses.nuget.org/Apache-2.0) at https://github.com/googleapis/google-cloud-dotnet
' Includes Google.Protobuf in unchanged form; Copyright 2008 Google Inc. All rights reserved. Copyright 2015, Google Inc.; licensed under the BSD-3-Clause license (https://licenses.nuget.org/BSD-3-Clause) at https://github.com/protocolbuffers/protobuf
' Includes Google.Api.Gax, Google.Api.Gax.Grpc and Google.Api.CommonProtos in unchanged form; Copyright 2016, Google LLC. All rights reserved. Copyright 2020 Google LLC; licensed under the BSD-3-Clause license (https://licenses.nuget.org/BSD-3-Clause) at https://github.com/googleapis/gax-dotnet
' Includes Google.Apis in unchanged form; Copyright (c) 2021 Google LLC; licensed under the Apache 2.0 license (https://licenses.nuget.org/Apache-2.0) at https://github.com/googleapis/google-api-dotnet-client
' Includes Google.Longrunning in unchanged form; Copyright (c) 2025 Google LLC; licensed under the Apache 2.0 license (https://licenses.nuget.org/Apache-2.0) at https://github.com/googleapis/google-cloud-dotnet
' Includes MarkdownToRTF in modified form; Copyright (c) 2025 Gustavo Hennig; original licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/GustavoHennig/MarkdownToRtf
' Includes Nito.AsyncEx and components in unchanged form; Copyright (c) 2014 StephenCleary; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/StephenCleary/AsyncEx
' Includes NetOffice libraries in unchanged form; Copyright (c) 2011-2015 Sebastian Lange, 2015-2020 Erika LeBlanc; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/netoffice/NetOffice-NuGet
' Includes Nito.Cancellation and Nito.Collections.Deque (Copyright (c) 2015 Stephen Cleary) and Nito.Disposables (Copyright (c) 2016 Stephen Cleary) in unchanged form, licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/StephenCleary
' Includes PDFsharp in unchanged form; Copyright (c) 2005-2026 empira Software GmbH, Troisdorf (Cologne Area), Germany; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://docs.pdfsharp.net/
' Includes System.Interactive.Async and System.Linq.Async in unchanged form; Copyright (c) .NET Foundation and Contributors; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/dotnet/reactive
' Includes Microsoft.Playwright (Playwright for .NET) in unchanged form; Copyright (c) 2020 Darío Kondratiuk and other contributors, with modifications copyright (c) Microsoft Corporation where stated in the source files; licensed under the MIT license (https://licenses.nuget.org/MIT) at https://github.com/microsoft/playwright-dotnet. Playwright driver, if bundled (Apache 2.0). Portions Copyright (c) Microsoft Corporation. Portions Copyright 2017 Google Inc.
' Includes adapted Lucide icon paths; Copyright (c) 2026 Lucide Icons and Contributors, with portions Copyright (c) 2013-present Cole Bemis (Feather); licensed under the ISC and MIT licenses (https://lucide.dev/license).
' Includes adapted Nord, Catppuccin, Tokyo Night, Dracula, Gruvbox and Solarized color palettes; Copyright (c) Sven Greb, Catppuccin, Enkia and Tokyo Night contributors, Dracula Theme, Pavel Pertsev (morhetz) and Ethan Schoonover respectively; licensed under the MIT license. No theme application or font binaries are included.
' Includes also various Microsoft distributables and libraries copyrighted by Microsoft Corporation and available, among others, under the Microsoft EULA, the applicable Visual Studio Community and Office licenses, the Microsoft.Web.WebView2 License (for Microsoft.Web.WebView2, see license on https://www.nuget.org/packages/Microsoft.Web.WebView2/ and below) and the MIT License (including Microsoft.Bcl.*, Microsoft.Extensions.*, Microsoft.Identity.Client, Microsoft.Identity.Client.Extensions.Msal, Microsoft.IdentityModel.Abstractions, Microsoft.Win32.Registry, System.*, System.Security.*, System.CodeDom, DocumentFormat.OpenXml.*, Microsoft.ML.*, CommunityToolkit.HighPerformance licensed under MIT License) (https://licenses.nuget.org/MIT); Copyright (c) Microsoft Corporation and .NET Foundation and Contributors, as applicable.
' Includes libgcc_s_seh-1.dll (GCC runtime support) from Vosk for Windows x64; upstream licensing: GNU GPLv3 with GCC Runtime Library Exception 3.1 (where applicable); https://www.gnu.org/licenses/gcc-exception-3.1.html; source code: https://sources.debian.org/src/gcc-8/
' Includes libstdc++-6.dll (GNU C++ runtime) from Vosk for Windows x64; upstream licensing: GNU GPLv3 with GCC Runtime Library Exception 3.1; https://gcc.gnu.org/onlinedocs/libstdc++/manual/license.html; source code: https://sources.debian.org/src/gcc-8/
' Includes libwinpthread-1.dll (MinGW-w64 winpthreads runtime) from Vosk for Windows x64; upstream copyright/license notices: MIT and BSD-3-Clause; https://github.com/mingw-w64/mingw-w64/blob/master/mingw-w64-libraries/winpthreads/COPYING; source code: https://sources.debian.org/src/mingw-w64/

' The Word add-in calls the Draw.io online diagramming service/app (https://www.draw.io) via embed.diagrams.net for diagram editing (https://github.com/jgraph/drawio); copyright (c) 2026 by draw.io Ltd and draw.io AG (made available under Apache 2.0 license [https://github.com/jgraph/drawio?tab=Apache-2.0-1-ov-file])

' Licenses of Red Ink and of third-party components and further legal terms/notices are available in the installation folder and via https://redink.ai.
'
' Documentation for developers: See at the end of this file, throughout the code and the manual (https://redink.ai).

Option Explicit On
Option Strict Off

Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports SharedLibrary.SharedLibrary
Imports System.Globalization
Imports SharedLibrary.SharedLibrary.SharedMethods
Imports System.Net


Partial Public Class ThisAddIn

    Private Const DLLDIAGNOSTICS = False ' Whether to show diagnostics for loading native DLLs

    ' Hardcoded config values

    Public Shared Version As String = "V.010127" & SharedMethods.VersionQualifier
    Public Const AN As String = "Red Ink"
    Public Const AN2 As String = "redink"
    Public Const AN5 As String = "RI" ' for bubble comments 
    Public Const AN6 As String = "Inky" ' for chat

    Private Const ISearch_MinChars = 500         ' minimum characters for a search hit to be relevant
    Private Const ISearch_MaxChars = 4000        ' characters that will be used per search result (rest will be cut off); not applicable to WebView2 retriever
    Private Const ISearch_MaxCrawlErrors = 3     ' maximum number of errors before search is aborted
    Private Const ShortenPercent As Integer = 20
    Private Const SummaryPercent As Integer = 20
    Private Const NetTrigger As String = "(net)"
    Private Const LibTrigger As String = "(lib)"
    Private Const AllTrigger As String = "(all)"
    Private Const BubblesExtractTrigger As String = "(bubbles)"
    Private Const TPMarkupTrigger As String = "(rev)"
    Private Const TPMarkupTriggerL As String = "(rev:"
    Private Const TPMarkupTriggerR As String = ")"
    Private Const TPMarkupTriggerInstruct As String = "(rev[:user])"
    Private Const ExtTrigger As String = "{doc}"
    Private Const ExtDirTrigger As String = "{dir}"
    Private Const ExtUrlTrigger As String = "{url}"
    Private Const ExtTriggerFixed As String = "{[path]}"
    Private Const AddDocTrigger As String = "(adddoc)"
    Private Const MyStyleTrigger As String = "(mystyle)"
    Private Const MultiModelTrigger As String = "(multimodel)"
    Private Const NoFormatTrigger As String = "(noformat)"
    Private Const NoFormatTrigger2 As String = "(nf)"
    Private Const SameAsReplaceTrigger As String = "(sar)"
    Private Const KFTrigger As String = "(keepformat)"
    Private Const KFTrigger2 As String = "(kf)"
    Private Const KPFTrigger As String = "(keepparaformat)"
    Private Const KPFTrigger2 As String = "(kpf)"
    Private Const ObjectTrigger As String = "(file)"
    Private Const ObjectTrigger2 As String = "(clip)"
    Private Const ShowModel As String = "(model)"
    Private Const InPlacePrefix As String = "Replace:"
    Private Const NewdocPrefix As String = "Newdoc:"
    Private Const AddPrefix As String = "Append:"
    Private Const AddPrefix2 As String = "Add:"
    Private Const MarkupPrefix As String = "Markup:"
    Private Const MarkupPrefixDiff As String = "MarkupDiff:"
    Private Const MarkupPrefixDiffW As String = "MarkupDiffW:"
    Private Const MarkupPrefixWord As String = "MarkupWord:"
    Private Const MarkupPrefixRegex As String = "MarkupRegex:"
    Private Const MarkupPrefixAll As String = "Markup[Diff|DiffW|Word|Regex]:"
    Private Const PurePrefix As String = "Pure:"
    Private Const ClipboardPrefix As String = "Clipboard:"
    Private Const ClipboardPrefix2 As String = "Clip:"
    Private Const FilePrefix As String = "File:"
    Private Const FilePrefix2 As String = "Files:"
    Private Const PanePrefix As String = "Pane:"
    Private Const BubblesPrefix As String = "Bubbles:"
    Private Const PushbackPrefix As String = "Reply:"
    Private Const PushbackPrefix2 As String = "Pushback:"
    Private Const SlidesPrefix As String = "Slides:"
    Private Const ChartPrefix As String = "Chart:"
    Private Const ChartPrefixApp As String = "Appchart:"
    Private Const AssemblePrefix As String = "Assemble:"
    Private Const BubbleCutText As String = " (" & ChrW(&H2702) & ")"
    Private Const SearchNextTrigger As String = "Next:"
    Private Const BoWTrigger As String = "(bow)"
    Private Const ChunkTrigger As String = "(iterate)"
    Private Const EmbedTrigger As String = "(embed)"
    Private Const FormPrefix As String = "Form:"
    Private Const RefreshTrigger As String = "(refresh)"
    Private Const ToolSelectionTrigger As String = "(agents)"  ' Trigger in OtherPrompt to re-select tools for tooling-enabled models.
    Private Const ToolTrigger As String = "(ag)"
    Public Const ToolFriendlyName As String = "Agents"  ' How to refer to tools (e.g., sources) towards the user
    Private Const KbTrigger As String = SharedLibrary.SharedLibrary.KnowledgeTriggerHelper.KbTrigger          ' "(kb)"
    Private Const KbTriggerPrefix As String = SharedLibrary.SharedLibrary.KnowledgeTriggerHelper.KbTriggerPrefix ' "(kb:"

    Private Const MaxFilibuster As Integer = 10000 ' Maximum number of words for filibuster mode 
    Private Const ArgueAgainstDefault As Integer = 50 ' Number of words to propose for Argue Against

    Private Const RegexSeparator1 As String = "|||"  ' Set also in SharedLibrary
    Private Const RegexSeparator2 As String = "§§§"  ' Set also in SharedLibrary 
    Private Const RIMenu = AN
    Private Const OldRIMenu = AN & " " & ChrW(&HD83D) & ChrW(&HDC09)
    Private Const MinHelperVersion = 1 ' Minimum version of the helper file that is required

    Public Const IgnoreMarkups As Boolean = False ' Whether to ignore markups in the text when doing a search

    ' MarkupMethod 2 & 5

    ' Set to True to enable optional sentence-level diff switching in the surgical markup engine.
    ' When a sentence is almost entirely rewritten (retention below the threshold, and the sentence
    ' contains no field/footnote/endnote/paragraph-format placeholder and no paragraph/line break),
    ' it is applied as a single tracked delete + insert for cleaner, more readable revisions.
    ' When False, the engine keeps the original word-level behavior fully unchanged.
    Public Shared SurgicalSentenceDiffEnabled As Boolean = True

    ' Maximum fraction of the original sentence's words that may survive for a collapse to occur
    ' (0.2 = collapse only when roughly 80% or more of the words changed).
    Private Const SurgicalSentenceRetentionThreshold As Double = 0.2

    ' Minimum trimmed length (in characters) a sentence must have on both sides before it may be
    ' collapsed. Shorter fragments are already emitted as a single cluster, so collapsing them
    ' would only reduce readability without saving work.
    Private Const SurgicalSentenceMinLength As Integer = 25

    ' Voice Processing

    Private Const VoskSource = "https://alphacephei.com/vosk/models"
    Private Const WhisperSource = "https://huggingface.co/ggerganov/whisper.cpp/tree/main"

    Public Shared WhisperSupportedLanguages As New HashSet(Of String) From {
                            "af", "sq", "am", "ar", "hy", "as", "az", "ba", "eu", "be", "bn", "bs", "br", "bg",
                            "ca", "zh", "hr", "cs", "da", "nl", "en", "et", "fo", "fi", "fr", "gl", "ka", "de",
                            "el", "gu", "ht", "ha", "he", "hi", "hu", "is", "id", "it", "ja", "jv", "kn", "kk",
                            "km", "rw", "ky", "ko", "lv", "lt", "lb", "mk", "mg", "ms", "ml", "mt", "mi", "mr",
                            "mn", "my", "ne", "no", "oc", "ps", "fa", "pl", "pt", "pa", "ro", "ru", "sa", "sr",
                            "sd", "si", "sk", "sl", "so", "es", "su", "sw", "sv", "tl", "tg", "ta", "tt", "te",
                            "th", "tr", "uk", "ur", "uz", "vi", "cy", "yi", "yo", "zu", "auto"
                        }

    Public Shared GoogleTTSsupportedLanguages As String() = {
            "en-US", "en-GB", "de-DE", "fr-FR", "es-ES", "it-IT",
            "af-ZA", "sq-AL", "am-ET", "ar-SA", "eu-ES", "bn-BD",
            "bs-BA", "bg-BG", "yue-HK", "ca-ES", "zh-CN", "zh-TW",
            "hr-HR", "cs-CZ", "da-DK", "nl-NL", "en-AU", "en-IN",
            "en-NG", "et-EE", "fil-PH", "fi-FI", "fr-CA", "gl-ES",
            "el-GR", "gu-IN", "ha-NG", "he-IL", "hi-IN", "hu-HU",
            "is-IS", "id-ID", "ja-JP", "jv-ID", "kn-IN", "km-KH",
            "ko-KR", "la-LA", "lv-LV", "lt-LT", "ms-MY", "ml-IN",
            "mr-IN", "my-MM", "ne-NP", "nb-NO", "pl-PL", "pt-BR",
            "pt-PT", "pa-IN", "ro-RO", "ru-RU", "sr-RS", "si-LK",
            "sk-SK", "es-US", "su-ID", "sw-KE", "sv-SE", "ta-IN",
            "te-IN", "th-TH", "tr-TR", "uk-UA", "ur-PK", "vi-VN", "cy-GB"
        }

    ' Human-readable descriptions for each OpenAI voice.
    Private Shared ReadOnly OpenAIDescriptions As New Dictionary(Of String, String) From {
    {"alloy", "Neutral: balanced and versatile (default, general purpose)"},
    {"echo", "Male: warm, natural, conversational"},
    {"fable", "Male: expressive storyteller (ideal for narration)"},
    {"onyx", "Male: deep, authoritative, strong presence"},
    {"nova", "Female: bright, energetic, modern"},
    {"shimmer", "Female: clear, expressive, polished"}
}


    Private Const TTS_OpenAI_Model = "tts-1-hd"

    Private Shared ReadOnly OpenAIVoices As String() = OpenAIDescriptions.Keys.ToArray()
    Private Shared ReadOnly OpenAILanguages As String() = {
    "de", "en", "es", "fr", "it", "ja", "ko", "pt", "ru", "zh",
    "ar", "bg", "ca", "cs", "da", "el", "et", "fi", "hi", "hu",
    "id", "nl", "no", "pl", "ro", "sv", "th", "tr", "uk", "vi"
}

    Private Const Code_JsonTemplateFormatter As String = "Public Module JsonTemplateFormatter" & vbCrLf & "''' <summary>" & vbCrLf & "''' Hauptfunktion für JSON-String + Template" & vbCrLf & "''' </summary>" & vbCrLf & "Public Function FormatJsonWithTemplate(json As String, ByVal template As String) As String" & vbCrLf & "    Dim jObj As JObject" & vbCrLf & "    Try" & vbCrLf & "        jObj = JObject.Parse(json)" & vbCrLf & "    Catch ex As Newtonsoft.Json.JsonReaderException" & vbCrLf & "        Return $""[Fehler beim Parsen des JSON: {ex.Message}]""" & vbCrLf & "    End Try" & vbCrLf & "    NormalizeSources(jObj)" & vbCrLf & "    Return FormatJsonWithTemplate(jObj, template)" & vbCrLf & "End Function" & vbCrLf & "" & vbCrLf & "''' <summary>" & vbCrLf & "''' Hauptfunktion für direkten JObject + Template" & vbCrLf & "''' </summary>" & vbCrLf & "Public Function FormatJsonWithTemplate(jObj As JObject, ByVal template As String) As String" & vbCrLf & "    If String.IsNullOrWhiteSpace(template) Then Return """"" & vbCrLf & "    NormalizeSources(jObj)" & vbCrLf & "    ' Normalize CRLF / Platzhalter für Zeilenumbruch" & vbCrLf & "    template = template _" & vbCrLf & "        .Replace(""\\N"", vbCrLf) _" & vbCrLf & "        .Replace(""\\n"", vbCrLf) _" & vbCrLf & "        .Replace(""\\R"", vbCrLf) _" & vbCrLf & "        .Replace(""\\r"", vbCrLf)" & vbCrLf & "    template = Regex.Replace(template, ""<cr>"", vbCrLf, RegexOptions.IgnoreCase)" & vbCrLf & "    Dim hasLoop = Regex.IsMatch(template, ""\\{\\%\\s*for\\s+([^\\s\\%]+)\\s*\\%\\}"", RegexOptions.Singleline)" & vbCrLf & "    Dim hasPh = Regex.IsMatch(template, ""\\{([^}]+)\\}"")" & vbCrLf & "    ' === Einfache Fallbehandlung ===" & vbCrLf & "    If Not hasLoop AndAlso Not hasPh Then" & vbCrLf & "        ' Template enthält keine Platzhalter → als einfacher JSONPath behandeln" & vbCrLf & "        Return FindJsonProperty(jObj, template)" & vbCrLf & "    End If" & vbCrLf & "    ' === Schleifen-Blöcke ===" & vbCrLf & "    Dim loopRegex = New Regex(""\\{\\%\\s*for\\s+([^%\\s]+)\\s*\\%\\}(.*?)\\{\\%\\s*endfor\\s*\\%\\}"", RegexOptions.Singleline Or RegexOptions.IgnoreCase)" & vbCrLf & "    Dim mLoop = loopRegex.Match(template)" & vbCrLf & "    While mLoop.Success" & vbCrLf & "        Dim fullBlock = mLoop.Value" & vbCrLf & "        Dim rawPath = mLoop.Groups(1).Value.Trim()" & vbCrLf & "        Dim innerTpl = mLoop.Groups(2).Value" & vbCrLf & "        Dim path = If(rawPath.StartsWith(""$""), rawPath, ""$."" & rawPath)" & vbCrLf & "        Dim tokens = jObj.SelectTokens(path)" & vbCrLf & "        Dim items = tokens.SelectMany(Function(t)" & vbCrLf & "            If t.Type = JTokenType.Array Then" & vbCrLf & "                Return CType(t, JArray).OfType(Of JObject)()" & vbCrLf & "            ElseIf t.Type = JTokenType.Object Then" & vbCrLf & "                Return {CType(t, JObject)}" & vbCrLf & "            Else" & vbCrLf & "                Return Enumerable.Empty(Of JObject)()" & vbCrLf & "            End If" & vbCrLf & "        End Function)" & vbCrLf & "        Dim rendered = items.Select(Function(o) FormatJsonWithTemplate(o, innerTpl)).ToArray()" & vbCrLf & "        template = template.Replace(fullBlock, If(rendered.Any, String.Join(vbCrLf & vbCrLf, rendered), """"))" & vbCrLf & "        mLoop = loopRegex.Match(template)" & vbCrLf & "    End While" & vbCrLf & "    ' === Platzhalter (non-gierig) ===" & vbCrLf & "    Dim phRegex = New Regex(""\\{(.+?)\\}"", RegexOptions.Singleline)" & vbCrLf & "    Dim result = template" & vbCrLf & "    For Each mPh As Match In phRegex.Matches(template)" & vbCrLf & "        Dim fullPh = mPh.Value" & vbCrLf & "        Dim content = mPh.Groups(1).Value" & vbCrLf & "        ' HTML- oder No-CR-Flag?" & vbCrLf & "        Dim isHtml As Boolean = False" & vbCrLf & "        Dim isNoCr As Boolean = False" & vbCrLf & "        If content.StartsWith(""htmlnocr:"", StringComparison.OrdinalIgnoreCase) Then" & vbCrLf & "            isHtml = True" & vbCrLf & "            isNoCr = True" & vbCrLf & "            content = content.Substring(""htmlnocr:"".Length)" & vbCrLf & "        ElseIf content.StartsWith(""html:"", StringComparison.OrdinalIgnoreCase) Then" & vbCrLf & "            isHtml = True" & vbCrLf & "            content = content.Substring(""html:"".Length)" & vbCrLf & "        ElseIf content.StartsWith(""nocr:"", StringComparison.OrdinalIgnoreCase) Then" & vbCrLf & "            isNoCr = True" & vbCrLf & "            content = content.Substring(""nocr:"".Length)" & vbCrLf & "        End If" & vbCrLf & "        ' Nur am ersten ""|"" trennen" & vbCrLf & "        Dim parts = content.Split(New Char() {""|""c}, 2)" & vbCrLf & "        Dim pathPh = parts(0).Trim()" & vbCrLf & "        Dim remainder = If(parts.Length > 1, parts(1), String.Empty)" & vbCrLf & "        ' Separator-Override (z.B. ""/"") oder Mapping-Definition (enthält ""="")" & vbCrLf & "        Dim sep As String = vbCrLf" & vbCrLf & "        Dim mappings As Dictionary(Of String, String) = Nothing" & vbCrLf & "        If Not String.IsNullOrEmpty(remainder) Then" & vbCrLf & "            If remainder.Contains(""=""c) Then" & vbCrLf & "                mappings = ParseMappings(remainder)" & vbCrLf & "            Else" & vbCrLf & "                sep = remainder.Replace(""\\n"", vbCrLf)" & vbCrLf & "            End If" & vbCrLf & "        End If" & vbCrLf & "        Dim replacement = RenderTokens(jObj, pathPh, sep, isHtml, isNoCr, mappings)" & vbCrLf & "        result = result.Replace(fullPh, replacement)" & vbCrLf & "    Next" & vbCrLf & "    Return result" & vbCrLf & "End Function" & vbCrLf & "" & vbCrLf & "''' <summary>" & vbCrLf & "''' Wandelt ausgewählte Tokens in einen String um, wendet Mapping, HTML→Markdown und No-CR an." & vbCrLf & "''' </summary>" & vbCrLf & "Private Function RenderTokens(" & vbCrLf & "    jObj As JObject," & vbCrLf & "    path As String," & vbCrLf & "    sep As String," & vbCrLf & "    isHtml As Boolean," & vbCrLf & "    isNoCr As Boolean," & vbCrLf & "    mappings As Dictionary(Of String, String)" & vbCrLf & ") As String" & vbCrLf & "    Try" & vbCrLf & "        If Not path.StartsWith(""$"") AndAlso Not path.StartsWith(""@"") Then" & vbCrLf & "            path = ""$."" & path" & vbCrLf & "        End If" & vbCrLf & "        Dim tokens = jObj.SelectTokens(path)" & vbCrLf & "        Dim list As New List(Of String)" & vbCrLf & "        For Each t In tokens" & vbCrLf & "            Dim raw = t.ToString()" & vbCrLf & "            ' Mapping anwenden, falls definiert" & vbCrLf & "            If mappings IsNot Nothing AndAlso mappings.ContainsKey(raw) Then raw = mappings(raw)" & vbCrLf & "            ' HTML→Markdown, falls gewünscht" & vbCrLf & "            If isHtml Then raw = HtmlToMarkdownSimple(raw)" & vbCrLf & "            ' No-CR: alle Zeilenumbrüche durch Leerzeichen" & vbCrLf & "            'If isNoCr Then raw = Regex.Replace(raw, ""[\\r\\n]+"", "" "").Trim()" & vbCrLf & "            If isNoCr Then" & vbCrLf & "                ' 1) Turn all line-breaks into single spaces" & vbCrLf & "                raw = Regex.Replace(raw, ""[\\r\\n]+"", "" "")" & vbCrLf & "                ' 2) Collapse any run of whitespace into one space" & vbCrLf & "                raw = Regex.Replace(raw, ""\\s{2,}"", "" "")" & vbCrLf & "                ' 3) Remove common Unicode bullet characters only" & vbCrLf & "                raw = Regex.Replace(raw, ""[\\u2022\\u2023\\u25E6]"", String.Empty)" & vbCrLf & "                ' 4) Trim leading/trailing spaces" & vbCrLf & "                raw = raw.Trim()" & vbCrLf & "            End If" & vbCrLf & "            list.Add(raw)" & vbCrLf & "        Next" & vbCrLf & "        Return If(list.Count = 0, """", String.Join(sep, list))" & vbCrLf & "    Catch ex As System.Exception" & vbCrLf & "        Return """"" & vbCrLf & "    End Try" & vbCrLf & "End Function" & vbCrLf & "" & vbCrLf & "''' <summary>" & vbCrLf & "''' Parst Mapping-Definitionen der Form ""key1=Text1;key2=Text2;…""" & vbCrLf & "''' </summary>" & vbCrLf & "Private Function ParseMappings(defs As String) As Dictionary(Of String, String)" & vbCrLf & "    Dim dict As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)" & vbCrLf & "    For Each pair In defs.Split("";""c)" & vbCrLf & "        Dim kv = pair.Split(New Char() {""=""c}, 2)" & vbCrLf & "        If kv.Length = 2 Then dict(kv(0).Trim()) = kv(1).Trim()" & vbCrLf & "    Next" & vbCrLf & "    Return dict" & vbCrLf & "End Function" & vbCrLf & "" & vbCrLf & "''' <summary>" & vbCrLf & "''' Einfacher HTML→Markdown-Konverter (inkl. SPAN → *italic*)" & vbCrLf & "''' </summary>" & vbCrLf & "Public Function HtmlToMarkdownSimple(html As String) As String" & vbCrLf & "    Dim s = WebUtility.HtmlDecode(html)" & vbCrLf & "    ' Absätze → zwei Zeilenumbrüche            " & vbCrLf & "    s = Regex.Replace(s, ""</?p\\s*/?>"", vbCrLf & vbCrLf, RegexOptions.IgnoreCase)" & vbCrLf & "    ' Zeilenumbruch-Tags" & vbCrLf & "    s = Regex.Replace(s, ""<br\\s*/?>"", vbCrLf, RegexOptions.IgnoreCase)" & vbCrLf & "    ' Fett/strong → **text**" & vbCrLf & "    s = Regex.Replace(s, ""<strong>(.*?)</strong>"", ""**$1**"", RegexOptions.IgnoreCase)" & vbCrLf & "    ' Kursiv/em → *text*" & vbCrLf & "    s = Regex.Replace(s, ""<em>(.*?)</em>"", ""*$1*"", RegexOptions.IgnoreCase)" & vbCrLf & "    ' SPAN-Tags → *text*" & vbCrLf & "    s = Regex.Replace(s, ""<span\\b[^>]*>(.*?)</span>"", ""*$1*"", RegexOptions.IgnoreCase)" & vbCrLf & "    ' Listenpunkte <li> → ""- text""" & vbCrLf & "    s = Regex.Replace(s, ""<li>(.*?)</li>"", ""- $1"" & vbCrLf, RegexOptions.IgnoreCase)" & vbCrLf & "    ' Fußnoten-Tags <fn>…</fn> → <sup>…</sup>" & vbCrLf & "    s = Regex.Replace(s, ""<fn>(.*?)</fn>"", ""<sup>$1</sup>"", RegexOptions.IgnoreCase)" & vbCrLf & "    ' Alle übrigen Tags entfernen" & vbCrLf & "    s = Regex.Replace(s, ""<(?!/?sup\\b)[^>]+>"", String.Empty, RegexOptions.IgnoreCase)" & vbCrLf & "    's = Regex.Replace(s, ""<[^>]+>"", String.Empty)" & vbCrLf & "    ' Mehrfache Zeilenumbrüche aufräumen" & vbCrLf & "    s = Regex.Replace(s, ""("" & vbCrLf & ""){3,}"", vbCrLf & vbCrLf)" & vbCrLf & "    Return s.Trim()" & vbCrLf & "End Function" & vbCrLf & "" & vbCrLf & "Private Sub NormalizeSources(jObj As JObject)" & vbCrLf & "    Dim srcToken = jObj.SelectToken(""sources"")" & vbCrLf & "    If srcToken IsNot Nothing AndAlso srcToken.Type = JTokenType.Array Then" & vbCrLf & "        Dim newArray As New JArray()" & vbCrLf & "        For Each item In CType(srcToken, JArray)" & vbCrLf & "            If item.Type = JTokenType.Array AndAlso item.Count >= 3 Then" & vbCrLf & "                Dim objStr = item(2).ToString()" & vbCrLf & "                Try" & vbCrLf & "                    Dim o = JObject.Parse(objStr)" & vbCrLf & "                    newArray.Add(o)" & vbCrLf & "                Catch ex As System.Exception" & vbCrLf & "                    ' Ungültiges JSON überspringen" & vbCrLf & "                End Try" & vbCrLf & "            ElseIf item.Type = JTokenType.Object Then" & vbCrLf & "                newArray.Add(item)" & vbCrLf & "            End If" & vbCrLf & "        Next" & vbCrLf & "        jObj(""sources"") = newArray" & vbCrLf & "    End If" & vbCrLf & "End Sub" & vbCrLf & "" & vbCrLf & "End Module"

    Private Const SP_GenerateResponseKey As String = "I have code that will generate from a JSON string an Markdown output using a Template, which the code will parse together with the JSON file. I want you to create me a working template taking into account (i) the code, (ii) the structure of the JSON file and (iii) my instructions. If the JSON has arrays, make sure you correctly handle them. To produce your output, first provide the barebones template one one single line (do not use placeholders, provide the text how template should look like; for linebreaks, use only <cr>), then provide a brief explanation without any formatting. I will provide you in the following first the code, and then you will get the (sample) JSON file and my instructions. Follow them carefully."

    Private Const NER_Model = "anon\model.onnx"
    Private Const NER_Token = "anon\bpe.model"
    Private Const NER_Label = "anon\label_map.txt"
    Private Const Embed_Model = "embed\model.onnx"
    Private Const Embed_Vocab = "embed\vocab.txt"
    Private Default_Embed_Min_Score As Double = 0.2
    Private Default_Embed_Top_K As Integer = 5
    Private Default_Embed_Chunks As Integer = 2
    Private Default_Embed_Overlap As Integer = 1
    Private Default_Embed_Chunks_bow As Integer = 1
    Private Default_Embed_Overlap_bow As Integer = 0

    Public Shared DragDropFormLabel As String = ""
    Public Shared DragDropFormFilter As String = ""

    Public Shared TTSDefaultFile As String = $"{AN2}-output.mp3"
    Public Const TTSLargeText As Integer = 2500
    Public Shared hostTags As String() = {"H:", "Host:", "A:", "1:"}
    Public Shared guestTags As String() = {"G:", "Guest:", "Gast:", "B:", "2:"}
    Public Shared GoogleIdentifier As String = "googleapis.com"
    Public Shared OpenAIIdentifier As String = "openai.com"

    Public Shared TTS_googleAvailable As Boolean = False
    Private Shared TTS_googleSecondary As Boolean = False
    Public Shared TTS_openAIAvailable As Boolean = False
    Private Shared TTS_openAISecondary As Boolean = False
    Private Shared TTS_GoogleEndpoint As String = ""
    Private Shared TTS_OpenAIEndpoint As String = ""

    ' Tooling

    Public Const ToolingLog_AutoCloseDefaultSeconds As Integer = 20

    Public Const InternalToolSuffix As String = ""  ' Suffix displayed for the internal web tool in selection dialogs.

    Public Const InternalWebToolName As String = "web_content_retriever"
    Public Const InternalWebToolDescription As String =
        "Retrieves readable text from one or more web pages. By default it returns text only. " &
        "Optionally, the caller can request structured link extraction for any linked content."

    Public Const InternalWebToolDefinition As String =
        "{""name"":""web_content_retriever"",""description"":""Fetches and returns readable text from one or more web URLs. " &
        "By default this tool returns text only. " &
        "Optional behavior: set include_links=true to also extract structured hyperlinks; set expand_interactive_sections=true " &
        "to attempt opening accordions, tabs, details elements, and similar collapsed UI before extraction; set link_extensions " &
        "to filter extracted links to specific extensions such as pdf, docx, xlsx, zip, html, or any other extension. " &
        "IMPORTANT: Cannot access SharePoint, OneDrive, Teams, or other authenticated cloud storage URLs " &
        "(sharepoint.com, onedrive.com, 1drv.ms, teams.microsoft.com, :f:/). " &
        "Do NOT call this tool for such URLs — ask the user to download and attach the file(s) instead."",""parameters"":{""type"":""object"",""properties"":{" &
        """urls"":{""type"":""array"",""items"":{""type"":""string""},""description"":""One or more absolute URLs to fetch (preferred).""}," &
        """url"":{""type"":""string"",""description"":""Single absolute URL to fetch (alternative to urls).""}," &
        """include_links"":{""type"":""boolean"",""description"":""Optional. Default false. When true, include a structured <LINKS_n> JSON block for each URL.""}," &
        """link_extensions"":{""type"":""array"",""items"":{""type"":""string""},""description"":""Optional. Restrict extracted links to these extensions, for example ['pdf','docx']. Ignored unless include_links=true.""}," &
        """expand_interactive_sections"":{""type"":""boolean"",""description"":""Optional. Default false for tooling calls. When true, attempts to expand accordions, tabs, details sections, and similar collapsed UI before extraction.""}}}}" ' Runtime validates url/urls.

    Public Const InternalWebToolInstructionsPrompt As String =
        "web_content_retriever: Fetches readable text from web pages. " &
        "Call this tool when you need the actual page content behind a link. " &
        "Provide either urls (array of strings) or url (single string). " &
        "By default, this tool returns readable text only. " &
        "If you also need structured links to downloadable or linked content, explicitly set include_links=true. " &
        "If linked content may be hidden behind accordions, tabs, or collapsed sections, explicitly set expand_interactive_sections=true. " &
        "Optionally set link_extensions to restrict extracted links to specific extensions such as ['pdf'], ['docx'], or any other extension. " &
        "Return value is plain text content for each URL, optionally followed by a structured <LINKS_n> JSON block for each URL. " &
        "IMPORTANT BOUNDARY: This tool retrieves readable text and link metadata only. It does NOT download or preserve original binary file bytes. " &
        "If you call this tool on a direct PDF, DOCX, XLSX, PPTX, ZIP, image, audio, or other binary URL, the result is text extraction or page content — not a real downloadable file object. " &
        "Therefore, NEVER use this tool as a file-downloader and NEVER save its returned text as if it were the original PDF or other binary file. " &
        "If the user wants the actual remote file saved into the workspace, use a dedicated binary download tool if available; otherwise explain that the current toolset can analyze the content but cannot save the original remote binary file. " &
        "IMPORTANT FALLBACK RULE: If include_links=true returns zero matching links, and the page may be dynamically computing or revealing links client-side, then use js_run as a fallback with allow_network=true and navigate_url set to that page. " &
        "In js_run, the code is already the body of an async function, so it must return the final value explicitly at top level. " &
        "SHAREPOINT/ONEDRIVE LIMITATION: This tool CANNOT access SharePoint, OneDrive, Microsoft Teams, or any other " &
        "authenticated cloud storage URLs. URLs containing 'sharepoint.com', 'onedrive.com', '1drv.ms', " &
        "'teams.microsoft.com', or ':f:/' point to resources that require authentication and will NOT return " &
        "useful content. UNC paths (e.g. \\server\share\file.doc) that resolve to SharePoint will also fail. " &
        "If the user asks you to retrieve content from such a link, do NOT call this tool. Instead, explain " &
        "that you cannot remotely log into authenticated cloud storage and ask the user to download the file(s) " &
        "and provide them as direct attachments."

    Public Const InternalDownloadWebFilesToolName As String = "download_web_files"

    Public Const InternalDownloadWebFilesToolDefinition As String =
        "{""name"":""download_web_files"",""description"":""Downloads one or more remote files and saves the original binary bytes to disk. " &
        "Use this for real file downloads, not for text extraction. Only absolute HTTP/HTTPS URLs are allowed. " &
        "Authenticated SharePoint, OneDrive, Teams, and similar cloud storage URLs are not supported.""," &
        """parameters"":{""type"":""object"",""properties"":{" &
        """urls"":{""type"":""array"",""items"":{""type"":""string""},""description"":""Array of absolute HTTP/HTTPS URLs to download.""}," &
        """target_directory"":{""type"":""string"",""description"":""Optional relative target folder. If a writable workspace is active, this is resolved under the workspace root; otherwise under the safe download root.""}," &
        """overwrite"":{""type"":""boolean"",""description"":""Optional. Default false. If false, existing files are not overwritten; unique names are created instead.""}}" &
        ",""required"":[""urls""]}}"

    Public Const InternalDownloadWebFilesToolInstructionsPrompt As String =
        "download_web_files: Downloads one or more remote files and saves the original binary bytes to disk. " &
        "Use this only when the user wants the actual file saved locally. " &
        "Provide urls (required array). Optionally provide target_directory (relative subfolder under the current workspace when available; otherwise under the safe download root) and overwrite (boolean, default false). " &
        "Use this tool instead of web_content_retriever when the user wants the actual PDF or other binary file, not merely extracted text."

    ' Internet Search Tooling (available only when INI_ISearch is enabled and INI_ISearch_URL is configured)

    Public Const InternalSearchToolName As String = "internet_search"

    Public Const InternalSearchToolDefinition As String =
        "{""name"":""internet_search""," &
        """description"":""Searches the internet via the configured search engine, retrieves the top result pages, and returns their readable text content. Use this when you need up-to-date or factual information you are not confident about. PRIVACY: The query is sent to an external search engine. Never include personal data, confidential information, private names, case details, contract terms, internal identifiers, or any non-public information in the query. Only public figures, public institutions, published legislation, and other clearly public information may appear. If a useful query cannot be formed without non-public data, do not call this tool.""," &
        """parameters"":{""type"":""object"",""properties"":{" &
        """query"":{""type"":""string"",""description"":""The search query. MUST NOT contain personal data, confidential details, or any non-public information. Use only generic, anonymized, or publicly known terms.""}," &
        """max_results"":{""type"":""integer"",""description"":""Maximum number of search result pages to retrieve (default: 4, server-capped).""}," &
        """max_depth"":{""type"":""integer"",""description"":""Maximum crawl depth per result page. 0 = top-level only (default: 0, server-capped).""}},""required"":[""query""]}}"

    Public Const InternalSearchToolInstructionsPrompt As String =
        "internet_search: Searches the internet and returns readable text from the top result pages. " &
        "Call this tool when you need current or factual information you are not confident about. " &
        "Provide query (required string). Optionally provide max_results (integer, default 4) and max_depth (integer, default 0). " &
        "Return value includes the search query used, the URLs visited, and the page content for each qualifying result. " &
        "IMPORTANT PRIVACY CONSTRAINT: The search query is sent to an external search engine. " &
        "You MUST NOT include any personal data, confidential information, private names, " &
        "case details, contract terms, internal identifiers, email addresses, phone numbers, " &
        "account numbers, or any other non-public information in the query. " &
        "Only well-known public figures, public institutions, published legislation, " &
        "publicly available case law references, and other clearly public information may appear in queries. " &
        "If you cannot formulate a useful query without disclosing non-public information, " &
        "do NOT call this tool — instead respond based on your existing knowledge and state your uncertainty."


    ' Knowledge Store Tooling (available only when KnowledgeStorePath or KnowledgeStorePathLocal is configured)

    Public Const InternalKnowledgeToolName As String = "knowledge_search"

    Public Const InternalKnowledgeToolDefinition As String =
        "{""name"":""knowledge_search""," &
        """description"":""Searches the user's local knowledge store (a curated collection of documents such as contracts, policies, legal briefs, " &
        "manuals, and reference material) and returns the most relevant document content. Use this tool when the user's question " &
        "relates to their own documents, internal policies, past work, or reference material that would not be found on the public internet. " &
        "Do NOT use this tool for general knowledge questions or publicly available information — use your training data or internet_search instead.""," &
        """parameters"":{""type"":""object"",""properties"":{" &
        """query"":{""type"":""string"",""description"":""A natural language search query describing what information is needed from the knowledge store. " &
        "Supports optional prefixes: 'tag:tagname' to filter by tag, 'store:storename' to restrict to a specific store, " &
        "or both 'tag:tagname store:storename'. Without prefixes, all stores are searched by keyword relevance.""}," &
        """max_results"":{""type"":""integer"",""description"":""Maximum number of documents to retrieve (default: 5, max: 10).""}},""required"":[""query""]}}"

    Public Const InternalKnowledgeToolInstructionsPrompt As String =
        "knowledge_search: Searches the user's local knowledge store — a curated library of the user's own documents " &
        "(contracts, policies, briefs, manuals, templates, reference material, etc.). " &
        "Call this tool when the user's question relates to their own documents, internal policies, past work, or reference material. " &
        "Provide query (required string) describing the information needed. Optionally provide max_results (integer, default 5). " &
        "The query supports optional prefixes: 'tag:tagname' filters by document tag, 'store:storename' restricts to a specific knowledge store. " &
        "Return value is the text content of the most relevant documents, each tagged with the document name and store. " &
        "IMPORTANT: Do NOT use this tool for general knowledge or publicly available information — only for the user's own document library. " &
        "When citing information from the results, mention the document name so the user can locate the source."

    Public Shared SelectedToolNames As New List(Of String)()   ' Persisted list of selected tool names for tooling sessions.





    ' Declare variables publicly so that InterpolateAtRuntime can access them; case-sensitive

    Public TranslateLanguage As String
    Public SourceLanguage As String
    Public ShortenLength As Double
    Public FilibusterLength As Integer
    Public SummaryLength As Integer
    Public OtherPrompt As String = ""
    Public OtherPromptUnfilled As String = ""
    Public Dictionary As String = ""
    Public OutputLanguage As String = ""

    Public ReadOnly Property MaxToolIterations As Integer
        Get
            Return INI_ToolingMaximumIterations
        End Get
    End Property

    Public InsertDocs As String = ""
    Public MyStyleInsert As String = ""
    Public FormatInstruction As String = ""
    Public SearchTerms As String
    Public SearchContext As String

    Public ReadOnly Property CurrentDate As String
        Get
            Return "Current date (ISO 8601 yyyy-MM-dd): " &
                DateTime.Now.ToString("yyyy-MM-dd", Globalization.CultureInfo.InvariantCulture)
        End Get
    End Property

    Public ReadOnly Property LocalTimeContext As String
        Get
            Dim localNow As System.DateTimeOffset = System.DateTimeOffset.Now
            Dim localTz As System.TimeZoneInfo = System.TimeZoneInfo.Local
            Dim localZoneName As String = If(
                localTz.IsDaylightSavingTime(System.DateTime.Now),
                localTz.DaylightName,
                localTz.StandardName)

            Return "Current local runtime time (ISO 8601): " &
                localNow.ToString("yyyy-MM-dd HH:mm:ss zzz", Globalization.CultureInfo.InvariantCulture) &
                $". Local timezone: {localZoneName} ({localTz.Id}). Unless the user explicitly asks for UTC or another timezone, use this local timezone for user-facing dates and times."
        End Get
    End Property

    Public SysPrompt As String
    Public OldParty, NewParty As String
    Public SelectedText As String
    Public LibraryText As String
    Public LibResult As String
    Public SearchResult As String
    Public doc As String
    Public HostName As String
    Public GuestName As String
    Public Language As String
    Public Duration As String
    Public TargetAudience As String
    Public DialogueContext As String
    Public ExtraInstructions As String
    Public DiscussKnowledgeCache As String = ""


    <DllImport("user32.dll", SetLastError:=True)>
    Private Shared Function FindWindow(
                                ByVal lpClassName As String,
                                ByVal lpWindowName As String
                            ) As IntPtr
    End Function

    Private Function GetWordMainWindowHandle() As IntPtr
        SharedMethods.InitializeHostWindow("OpusApp")
        Return SharedMethods.GetHostWindowHandle()
    End Function

    Private mainThreadControl As New System.Windows.Forms.Control()
    Public StartupInitialized As Boolean = False
    Private _webView2StartupCleanupScheduled As Integer = 0
    ' Selection events are explicitly bound only after the configuration decision.
    Private wordApp As Microsoft.Office.Interop.Word.Application

    ' UI threading context and scheduler (captured at Startup)
    Private Shared _uiContext As SynchronizationContext
    Private Shared _uiScheduler As TaskScheduler
    ''' <summary>
    ''' Captured WindowsFormsSynchronizationContext for the Word UI/STA thread.
    ''' Used to marshal LogWindow creation and updates back to the UI thread,
    ''' regardless of whether the caller awaited with ConfigureAwait(False).
    ''' </summary>
    Public Shared UiSyncContext As System.Threading.SynchronizationContext
    Public Shared UiThreadId As Integer


    Private Shared Sub EnsureModernTls()
        Try
            AppContext.SetSwitch("Switch.System.Net.DontEnableSchUseStrongCrypto", False)
        Catch
        End Try

        Try
            AppContext.SetSwitch("Switch.System.Net.DontEnableSystemDefaultTlsVersions", False)
        Catch
        End Try

        Try
            ServicePointManager.Expect100Continue = False
        Catch
        End Try

        Try
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12
        Catch
            Try
                ServicePointManager.SecurityProtocol = CType(3072, SecurityProtocolType)
            Catch
            End Try
        End Try
    End Sub

    Private _hostModelessWindows As Global.SharedLibrary.SharedLibrary.HostModelessFormRegistry

    Friend Function RegisterHostModelessForm(form As System.Windows.Forms.Form) As System.Windows.Forms.IWin32Window
        If _hostModelessWindows Is Nothing Then
            Throw New System.InvalidOperationException("Office modeless window lifetime is not initialized.")
        End If
        Return _hostModelessWindows.Register(form)
    End Function

    Friend ReadOnly Property HostWindowLifetimeToken As System.Threading.CancellationToken
        Get
            If _hostModelessWindows Is Nothing Then
                Return New System.Threading.CancellationToken(True)
            End If
            Return _hostModelessWindows.ShutdownToken
        End Get
    End Property

    Friend Sub ShowHostModelessForm(form As System.Windows.Forms.Form)
        If _hostModelessWindows Is Nothing Then
            Throw New System.InvalidOperationException("Office modeless window lifetime is not initialized.")
        End If
        _hostModelessWindows.Show(form)
    End Sub

    Friend ReadOnly Property IsHostModelessClosing As System.Boolean
        Get
            Return _hostModelessWindows IsNot Nothing AndAlso _hostModelessWindows.IsClosing
        End Get
    End Property

    Private Sub CloseHostModelessWindows()
        Try
            Global.SharedLibrary.SharedLibrary.LogWindow.Shutdown()
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("Red Ink shared log shutdown failed: " & ex.Message)
        End Try
        Try
            If _hostModelessWindows IsNot Nothing Then _hostModelessWindows.CloseAll()
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("Red Ink modeless host shutdown failed: " & ex.Message)
            Try
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("MODELESS_HOST_SHUTDOWN_FAILED", ex.ToString())
            Catch
            End Try
        End Try
    End Sub

    Private Sub ThisAddIn_Startup() Handles Me.Startup
        Global.SharedLibrary.Agents.TextTools.PdfPageRenderer = AddressOf FlattenPdfToImageOnly
        Try
            InitializeOfficeHost()
        Catch ex As System.Exception
            System.Threading.Volatile.Write(startupAvailable, False)
            startupServicesEntered = True
            startupReason = "Red Ink could not initialize its Office integration. " & ex.Message & " Restart Office after correcting the problem."
            UpdateStartupStatus()
        End Try
    End Sub

    Private Sub InitializeOfficeHost()
        System.Threading.Volatile.Write(startupAvailable, False)
        _hostModelessWindows = New Global.SharedLibrary.SharedLibrary.HostModelessFormRegistry()
        _context.INIloaded = False
        _context.GPTSetupError = True


        ' Crash diagnostics: enabled only when the user's My.Settings.CrashLog is True.
        ' This flag is reconciled from INI_Crashlog after config load, so it takes effect
        ' on the next host launch. When False, no handlers are installed (zero overhead).
        Try
            RiCrashLogger.Initialize(
                "RedInk Word Add-in",
                Me.GetType().Assembly,
                My.Settings.CrashLog,
                True,
                RDV)
        Catch
        End Try

        ' Necessary for Update Handler to work correctly

        ' 1) Force the creation of the Control's handle on the Office UI thread
        Dim dummy = mainThreadControl.Handle

        _uiContext = Global.SharedLibrary.SharedLibrary.SharedMethods.CaptureOfficeUiContext()
        UiSyncContext = _uiContext
        UiThreadId = System.Threading.Thread.CurrentThread.ManagedThreadId
        _uiScheduler = TaskScheduler.FromCurrentSynchronizationContext()
        Global.SharedLibrary.SharedLibrary.LogWindow.InitializeUiDispatcher(_uiContext, _hostModelessWindows)

        ' 3) Give that Control to the UpdateHandler so it can Invoke on it
        UpdateHandler.MainControl = mainThreadControl

        ' 4) Capture the host window’s HWND.
        Dim hwnd As IntPtr = GetWordMainWindowHandle()
        UpdateHandler.HostHandle = hwnd

        ' Other tasks that need to be done at startup

        EnsureModernTls()

        SharedMethods.Initialize(Me.CustomTaskPanes)

        SharedLibrary.Agents.WordHostPolicy.Host = Me

        If System.Threading.SynchronizationContext.Current Is Nothing Then
            System.Threading.SynchronizationContext.SetSynchronizationContext(
        New System.Windows.Forms.WindowsFormsSynchronizationContext())
        End If

        wordApp = Application
        Try
            If wordApp IsNot Nothing Then
                RegisterWordStartupHandler("Startup.WindowActivate",
                    Sub()
                        AddHandler wordApp.WindowActivate, AddressOf WordApp_WindowActivate
                    End Sub)
                RegisterWordStartupHandler("Startup.DocumentOpen",
                    Sub()
                        AddHandler wordApp.DocumentOpen, AddressOf WordApp_DocumentOpen
                    End Sub)
                RegisterWordStartupHandler("Startup.NewDocument",
                    Sub()
                        AddHandler wordApp.NewDocument, AddressOf WordApp_NewDocument
                    End Sub)
                RegisterWordStartupHandler("Startup.ProtectedViewWindowOpen",
                    Sub()
                        AddHandler wordApp.ProtectedViewWindowOpen, AddressOf WordApp_ProtectedViewWindowOpen
                    End Sub)
                RegisterWordStartupHandler("Startup.ProtectedViewWindowBeforeEdit",
                    Sub()
                        AddHandler wordApp.ProtectedViewWindowBeforeEdit, AddressOf WordApp_ProtectedViewWindowBeforeEdit
                    End Sub)
                RegisterWordStartupHandler("Startup.ProtectedViewWindowActivate",
                    Sub()
                        AddHandler wordApp.ProtectedViewWindowActivate, AddressOf WordApp_ProtectedViewWindowActivate
                    End Sub)
                RegisterWordStartupHandler("Startup.DocumentChange",
                    Sub()
                        AddHandler wordApp.DocumentChange, AddressOf WordApp_DocumentChange
                    End Sub)
            Else
                mainThreadControl.BeginInvoke(CType(AddressOf DelayedStartupTasks, MethodInvoker))
                StartupInitialized = True
            End If
            If wordApp.Documents.Count > 0 Then
                'Run everything on the Office UI thread
                mainThreadControl.BeginInvoke(
                                            Sub()
                                                If StartupInitialized Then Return
                                                'Detach the one-shot startup hooks
                                                RemoveStartupHandlers()          'sets StartupInitialized = True
                                                DelayedStartupTasks()
                                            End Sub)
            End If
        Catch ex As System.Exception
            ' Handle exceptions gracefully.
        End Try
    End Sub

    Private Sub RegisterWordStartupHandler(eventName As System.String, subscribe As System.Action)
        If StartupInitialized OrElse _wordHostShuttingDown Then Return
        SetWordEventSubscription(eventName, True, subscribe)
        ' A startup callback can finish initialization during the COM AddHandler.
        ' Complete cleanup now and skip the remaining one-shot registrations.
        If StartupInitialized OrElse _wordHostShuttingDown Then RemoveStartupHandlers()
    End Sub

    Private Sub RemoveStartupHandlers()
        ' Mark startup first: COM unsubscription can deliver reentrant Word events.
        StartupInitialized = True
        SetWordEventSubscription("Startup.WindowActivate", False,
            Sub()
                RemoveHandler wordApp.WindowActivate, AddressOf WordApp_WindowActivate
            End Sub)
        SetWordEventSubscription("Startup.DocumentOpen", False,
            Sub()
                RemoveHandler wordApp.DocumentOpen, AddressOf WordApp_DocumentOpen
            End Sub)
        SetWordEventSubscription("Startup.NewDocument", False,
            Sub()
                RemoveHandler wordApp.NewDocument, AddressOf WordApp_NewDocument
            End Sub)
        SetWordEventSubscription("Startup.ProtectedViewWindowOpen", False,
            Sub()
                RemoveHandler wordApp.ProtectedViewWindowOpen, AddressOf WordApp_ProtectedViewWindowOpen
            End Sub)
        SetWordEventSubscription("Startup.ProtectedViewWindowBeforeEdit", False,
            Sub()
                RemoveHandler wordApp.ProtectedViewWindowBeforeEdit, AddressOf WordApp_ProtectedViewWindowBeforeEdit
            End Sub)
        SetWordEventSubscription("Startup.ProtectedViewWindowActivate", False,
            Sub()
                RemoveHandler wordApp.ProtectedViewWindowActivate, AddressOf WordApp_ProtectedViewWindowActivate
            End Sub)
        SetWordEventSubscription("Startup.DocumentChange", False,
            Sub()
                RemoveHandler wordApp.DocumentChange, AddressOf WordApp_DocumentChange
            End Sub)
        LogWordSelectionTrackingStatus("StartupHandlersRemoved")
    End Sub

    Private Shared Function EnsureUIThread() As Global.SharedLibrary.SharedLibrary.OfficeUiThreadAwaitable
        ' Await posts the continuation itself; a posted no-op Task cannot switch an MTA caller.
        Return New Global.SharedLibrary.SharedLibrary.OfficeUiThreadAwaitable(
            _uiContext, UiThreadId, Globals.ThisAddIn.HostWindowLifetimeToken)
    End Function


    Private Sub WordApp_WindowActivate(ByVal Doc As Word.Document, ByVal Wn As Word.Window)
        If StartupInitialized Then Return
        RemoveStartupHandlers()
        DelayedStartupTasks()
    End Sub

    Private Sub WordApp_DocumentOpen(doc As Word.Document)
        If StartupInitialized Then Return
        RemoveStartupHandlers()
        DelayedStartupTasks()
    End Sub

    Private Sub WordApp_NewDocument(doc As Word.Document)
        If StartupInitialized Then Return
        RemoveStartupHandlers()
        DelayedStartupTasks()
    End Sub


    ' Fires when a file opens in Protected View.
    Private Sub WordApp_ProtectedViewWindowOpen(
            pvWin As Microsoft.Office.Interop.Word.ProtectedViewWindow)
        If StartupInitialized Then Return
        RemoveStartupHandlers()
        DelayedStartupTasks()
    End Sub

    ' Fires just before the user clicks “Edit” in Protected View.
    Private Sub WordApp_ProtectedViewWindowBeforeEdit(
            pvWin As Microsoft.Office.Interop.Word.ProtectedViewWindow,
            ByRef Cancel As Boolean)
        If StartupInitialized Then Return
        RemoveStartupHandlers()
        DelayedStartupTasks()
    End Sub

    ' Fires when the Protected View window is activated.
    Private Sub WordApp_ProtectedViewWindowActivate(
            pvWin As Microsoft.Office.Interop.Word.ProtectedViewWindow)
        If StartupInitialized Then Return
        RemoveStartupHandlers()
        DelayedStartupTasks()
    End Sub

    Private Sub WordApp_DocumentChange()
        If Not StartupInitialized Then
            RemoveStartupHandlers()
            DelayedStartupTasks()
        End If
    End Sub

    Private Sub DelayedStartupTasks()
        StartOfficeConfiguration("Word", AddressOf CompleteOfficeStartup)
    End Sub

    Private Sub CompleteOfficeStartup()
        Dim startupTimings As New System.Collections.Generic.List(Of String)()
        Dim totalStartupStopwatch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Try
            MeasureWordStartupStep("InitializeAddInFeatures", Sub() InitializeAddInFeatures(startupTimings), startupTimings)
            MeasureWordStartupStep("StartupHttpListener.schedule", Sub() StartupHttpListener(INI_WebServerBlock), startupTimings)
            ' Initialize Knowledge Store background indexing service.
            MeasureWordStartupStep("KnowledgeStore.schedule", Sub() InitializeKnowledgeStoreService(), startupTimings)

            Try
                If System.Threading.SynchronizationContext.Current Is Nothing Then
                    System.Threading.SynchronizationContext.SetSynchronizationContext(
                        New System.Windows.Forms.WindowsFormsSynchronizationContext())
                End If
                ' Touch a Control on the UI thread so the WindowsForms sync-context is fully active.
                Using anchor As New System.Windows.Forms.Control()
                    Dim h = anchor.Handle
                End Using
                SharedLibrary.SharedLibrary.SharedMethods.CleanupReusableLegacyWebView2Folders()
                SharedLibrary.Agents.WebView2JsSandbox.Initialize(
                    System.Threading.SynchronizationContext.Current)

                If System.Threading.Interlocked.CompareExchange(_webView2StartupCleanupScheduled, 1, 0) = 0 Then
                    Dim orphanedWebView2Profiles =
                        SharedLibrary.SharedLibrary.SharedMethods.CaptureOrphanedWebView2ProfileCleanupCandidates()
                    System.Threading.Tasks.Task.Run(
                        Sub()
                            Try
                                SharedLibrary.SharedLibrary.SharedMethods.CleanupOrphanedWebView2ProfileCandidates(
                                    orphanedWebView2Profiles)
                            Catch ex As System.Exception
                                System.Diagnostics.Debug.WriteLine(
                                    "[PERF] Background WebView2 profile cleanup failed: " & ex.Message)
                            End Try
                        End Sub)
                End If
            Catch
                ' js_run will report "sandbox_uninitialized" if this failed.
            End Try

            ' Warm the Python Agent version cache off the UI thread so the first tooling run
            ' does not pay the version-probe cost. The lazy path in ResolveAndValidateAvailability
            ' re-probes if this warm-up is skipped or the cache is cold.
            MeasureWordStartupStep("PythonAgentWarmup.schedule", Sub() PrimePythonAgentVersionCache(), startupTimings)
        Catch ex As System.Exception
            If _context IsNot Nothing AndAlso _context.INI_APIDebug Then
                startupTimings.Add("DelayedStartupTasks.ERROR=" & ex.GetType().FullName & ": " & ex.Message)
            End If
            Throw
        Finally
            totalStartupStopwatch.Stop()
            If _context IsNot Nothing AndAlso _context.INI_APIDebug Then
                startupTimings.Add(
                    "DelayedStartupTasks.total=" &
                    totalStartupStopwatch.ElapsedMilliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    " ms; uiThread=" &
                    (System.Threading.Thread.CurrentThread.ManagedThreadId = UiThreadId).ToString())
                QueueWordStartupTimingSnapshot(startupTimings)
            End If
        End Try
    End Sub

    ''' <summary>
    ''' Primes context-independent model/tool INI parsing and the skill/agent index off the
    ''' Word UI thread. The on-demand paths remain authoritative and retry on failure.
    ''' No Office COM or WinForms objects are touched by the background task.
    ''' </summary>
    Private Sub QueueModelAndAgentResourceWarmup()
        Try
            Dim alternateModelPath As String = SharedMethods.ExpandEnvironmentVariables(If(INI_AlternateModelPath, ""))
            Dim specialServicePath As String = SharedMethods.ExpandEnvironmentVariables(If(INI_SpecialServicePath, ""))
            Dim centralResourcePath As String = SharedMethods.ExpandEnvironmentVariables(If(INI_AgentResourcesPath, ""))
            Dim localResourcePath As String = SharedMethods.ExpandEnvironmentVariables(If(INI_AgentResourcesPathLocal, ""))

            SharedLibrary.Agents.AgentResources.SetPaths(centralResourcePath, localResourcePath)

            System.Threading.Tasks.Task.Run(
                Sub()
                    Dim stopwatch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
                    Try
                        SharedMethods.WarmAlternativeModelsCache(alternateModelPath)
                        SharedMethods.WarmAlternativeModelsCache(specialServicePath)
                        SharedMethods.WarmAlternativeModelsDecryptCache(alternateModelPath, _context)
                        SharedMethods.WarmAlternativeModelsDecryptCache(specialServicePath, _context)
                        SharedLibrary.Agents.AgentResources.EnsureFresh()
                    Catch ex As System.Exception
                        System.Diagnostics.Debug.WriteLine("[PERF] Word startup warm-up failed: " & ex.Message)
                    Finally
                        stopwatch.Stop()
                        PerformanceLogger.LogDuration(
                            _context,
                            "Warmup",
                            "ModelToolResource",
                            stopwatch.ElapsedMilliseconds,
                            hostName:="Word")
                    End Try
                End Sub)
        Catch ex As System.Exception
            ' Non-fatal. Each on-demand path performs the same work if the cache is cold.
        End Try
    End Sub

    ''' <summary>
    ''' Fire-and-forget warm-up of the Python Agent version cache. Runs off the UI thread and never
    ''' throws; on failure the on-demand tool-registration path re-probes.
    ''' </summary>
    Private Sub PrimePythonAgentVersionCache()
        System.Threading.Tasks.Task.Run(
            Sub()
                Try
                    Dim configuration = SharedLibrary.Agents.PythonExecuteToolConfig.Parse(
                        SharedMethods.ExpandEnvironmentVariables(INI_PythonAgentPath))
                    If configuration IsNot Nothing Then
                        SharedLibrary.Agents.PythonExecuteToolCore.PrimeAvailabilityCache(configuration)
                    End If
                Catch ex As System.Exception
                    ' Non-fatal: the tool-registration path will re-probe on demand.
                End Try
            End Sub)
    End Sub

    Private Sub MarkdownEditorHostQuit() Handles Application.Quit
        CancelActiveToolingForHostExit()
        ShutdownTalkToMe()
        CloseHostModelessWindows()
        Global.SharedLibrary.SharedLibrary.MarkdownEditorForm.HostClosing("Word")
    End Sub

    Private Const startupCounterHostId As System.String = "WD"
    Private licenseCounterReporter As System.IDisposable

    Private Sub QuitOfficeForUpdate()
        Dim wordApp = DirectCast(Me.Application, Microsoft.Office.Interop.Word._Application)
        If wordApp.DisplayAlerts = Microsoft.Office.Interop.Word.WdAlertLevel.wdAlertsNone Then
            Throw New System.InvalidOperationException("Word has disabled save prompts.")
        End If
        Dim saveOption As System.Object = Microsoft.Office.Interop.Word.WdSaveOptions.wdPromptToSaveChanges
        wordApp.Quit(SaveChanges:=saveOption)
    End Sub

    Private Sub ThisAddIn_Shutdown() Handles Me.Shutdown
        startupStopping = True
        UpdateHandler.RestartOfficeAfterUpdate = Nothing
        System.Threading.Volatile.Write(startupAvailable, False)
        If licenseCounterReporter IsNot Nothing Then
            licenseCounterReporter.Dispose()
            licenseCounterReporter = Nothing
        End If
        CancelActiveToolingForHostExit()
        CloseHostModelessWindows()
        Global.SharedLibrary.SharedLibrary.MarkdownEditorForm.HostClosing("Word")
        Try
            RiCrashLogger.Shutdown("ThisAddIn_Shutdown was called.")
        Catch
        End Try
        ShutdownTalkToMe()
        ShutdownKnowledgeStoreService()
        Try
            SharedLibrary.Agents.BrowserTools.Shutdown()
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("BrowserTools.Shutdown failed: " & ex.Message)
        End Try
        ShutdownHttpListener()
        RemoveOldContextMenu()
    End Sub

    Public Sub InitializeAddInFeatures(Optional startupTimings As System.Collections.Generic.List(Of String) = Nothing)
        If Not StartupCommandsAvailable Then Return

        LogWordSelectionTrackingStatus("Startup")
        MeasureWordStartupStep("ModelAndAgentWarmup.schedule", Sub() QueueModelAndAgentResourceWarmup(), startupTimings)

        ' Reconcile the persisted CrashLog switch with the INI parameter. Any change
        ' takes effect on the next host launch (the INI is read after ThisAddIn_Startup).
        MeasureWordStartupStep(
            "CrashLogSetting.reconcile",
            Sub()
                Try
                    If My.Settings.CrashLog <> INI_Crashlog Then
                        My.Settings.CrashLog = INI_Crashlog
                        My.Settings.Save()
                    End If
                Catch ex As System.Exception
                End Try
            End Sub,
            startupTimings)

        If DLLDIAGNOSTICS Then
            MeasureWordStartupStep("DllDiagnostics", Sub() WriteDllLoadDiagnosticsIfEnabled(), startupTimings)
        End If

        ' Restore the previously selected primary model (if multi-model is configured).
        MeasureWordStartupStep(
            "PrimaryModel.restore",
            Sub()
                If _context.INIloaded Then
                    Try
                        Dim saved = PrimaryModelManager.LoadSavedModelNumber()
                        If PrimaryModelManager.GetAvailableModels().Count > 0 Then
                            ' Try saved selection first; fall back to model 1 if it no longer exists.
                            If Not PrimaryModelManager.SelectModel(_context, saved) Then
                                PrimaryModelManager.SelectModel(_context, PrimaryModelManager.GetAvailableModels()(0))
                            End If
                        End If
                    Catch ex As System.Exception
                        ' non-critical
                    End Try
                End If
            End Sub,
            startupTimings)

        MeasureWordStartupStep("ContextMenu.schedule", Sub() AddContextMenu(), startupTimings)

        ' Reporting checks the stored, verified licence itself. INIloaded also
        ' depends on model setup and must not suppress a valid license count.
        If _context IsNot Nothing Then
            MeasureWordStartupStep(
                "LicenseCounter.schedule",
                Sub()
                    If licenseCounterReporter IsNot Nothing Then licenseCounterReporter.Dispose()
                    licenseCounterReporter = Global.SharedLibrary.SharedLibrary.SharedMethods.StartLicenseCounterReporting(_context, "WD")
                End Sub,
                startupTimings)
        End If

        MeasureWordStartupStep(
            "UpdateCheck.schedule",
            Sub() UpdateHandler.PeriodicCheckForUpdates(INI_UpdateCheckInterval, RDV, INI_UpdatePath, _context, CreateStartupUpdateReview()),
            startupTimings)

        ' Initialize model menu buttons on the ribbon.
        MeasureWordStartupStep(
            "Ribbon.initialize",
            Sub()
                Try
                    If Globals.Ribbons.Ribbon1 IsNot Nothing Then
                        Globals.Ribbons.Ribbon1.UpdateModelsMenu()
                        Globals.Ribbons.Ribbon1.ApplyRibbonVisibilityConfiguration()
                    End If
                Catch ex As System.Exception
                    ' non-critical
                End Try
            End Sub,
            startupTimings)

    End Sub

    Private Sub MeasureWordStartupStep(
            label As String,
            action As System.Action,
            timings As System.Collections.Generic.List(Of String))

        Dim stopwatch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Try
            action.Invoke()
        Finally
            stopwatch.Stop()
            If _context IsNot Nothing AndAlso _context.INI_APIDebug Then
                Dim entry As String =
                    label & "=" &
                    stopwatch.ElapsedMilliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    " ms; uiThread=" &
                    (System.Threading.Thread.CurrentThread.ManagedThreadId = UiThreadId).ToString()
                If timings IsNot Nothing Then timings.Add(entry)
            End If
        End Try
    End Sub

    Private Sub QueueWordStartupTimingSnapshot(timings As System.Collections.Generic.List(Of String))
        PerformanceLogger.LogStartupSnapshot(_context, "Word", Version, timings)
    End Sub


    ' Bridge to SharedLibrary
    Public Sub InitializeConfig(FirstTime As Boolean, Reload As Boolean)
        If Not StartupCommandsAvailable Then Return
        _context.InitialConfigFailed = False
        _context.RDV = "Word (" & Version & ")"
        SharedMethods.InitializeConfig(_context, FirstTime, Reload)
        SharedMethods.RegisterDictationHost(_context)
        LogWordSelectionTrackingStatus("ConfigurationReload")
    End Sub
    Private Function INIValuesMissing() As Boolean
        If Not StartupCommandsAvailable Then Return True
        Return SharedMethods.INIValuesMissing(_context)
    End Function
    Public Shared Async Function PostCorrection(inputText As String, Optional ByVal UseSecondAPI As Boolean = False) As Task(Of String)
        Return Await SharedMethods.PostCorrection(_context, inputText, UseSecondAPI)
    End Function
    Public Shared Async Function LLM(ByVal promptSystem As String, ByVal promptUser As String, Optional ByVal Model As String = "", Optional ByVal Temperature As String = "", Optional ByVal Timeout As Long = 0, Optional ByVal UseSecondAPI As Boolean = False, Optional ByVal Hidesplash As Boolean = False, Optional ByVal AddUserPrompt As String = "", Optional ByVal FileObject As String = "", Optional ByVal ToolExecution As Boolean = False, Optional cancellationToken As System.Threading.CancellationToken = Nothing, Optional EnsureUI As Boolean = True, Optional transportRetryProfile As Global.SharedLibrary.SharedLibrary.LlmTransportRetryProfile = Global.SharedLibrary.SharedLibrary.LlmTransportRetryProfile.Inherit) As System.Threading.Tasks.Task(Of String)
        Dim Response = Await SharedMethods.LLM(_context, promptSystem, promptUser, Model, Temperature, Timeout, UseSecondAPI, Hidesplash, AddUserPrompt, FileObject, cancellationToken, ToolExecution:=ToolExecution, transportRetryProfile:=transportRetryProfile)
        If EnsureUI Then
            Await EnsureUIThread()
        End If
        Return Response
    End Function
    Private Sub ShowSettingsWindow(Settings As Dictionary(Of String, String), SettingsTips As Dictionary(Of String, String))
        SharedMethods.ShowSettingsWindow(Settings, SettingsTips, _context)
    End Sub
    Private Function ShowPromptSelector(filePath As String, filePathlocal As String, enableMarkup As Boolean, enableBubbles As Boolean) As (String, Boolean, Boolean, Boolean)
        Return SharedMethods.ShowPromptSelector(filePath, filePathlocal, enableMarkup, enableBubbles, _context)
    End Function


    Public Enum CustomWdKey
        wdKeyUp = 38
        wdKeyDown = 40
        wdKeyLeft = 37
        wdKeyRight = 39
        wdKeySpace = 32
    End Enum

    Private automationObject As BridgeSubs

    Protected Overrides Function RequestComAddInAutomationService() As Object
        If automationObject Is Nothing Then
            automationObject = New BridgeSubs()
        End If
        Return automationObject
    End Function

    Private Sub WriteDllLoadDiagnosticsIfEnabled()
        Try
            If _context Is Nothing Then Return
            If Not _context.INIloaded Then
                RecordOptionalStartupNotice("Cannot generate RI DLL load diagnostics because the configuration could not be loaded.")
                Return
            End If
            If Not _context.INI_APIDebug Then Return

            Dim diagnosticsDirectory As String =
                System.IO.Path.GetDirectoryName(RiCrashLogger.LogFilePath)

            If String.IsNullOrWhiteSpace(diagnosticsDirectory) Then
                diagnosticsDirectory =
                    System.IO.Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                        "redink")
            End If

            If String.IsNullOrWhiteSpace(diagnosticsDirectory) Then
                RecordOptionalStartupNotice("Cannot generate RI DLL load diagnostics because the diagnostics path is invalid.")
                Return
            End If

            Try
                System.IO.Directory.CreateDirectory(diagnosticsDirectory)
            Catch ex As Exception
                RecordOptionalStartupNotice("Cannot generate RI DLL load diagnostics because the diagnostics directory could not be created.")
                Return
            End Try

            Dim outputPath As String = System.IO.Path.Combine(diagnosticsDirectory, "RI_DLL_Loaded.txt")
            Dim report As New System.Text.StringBuilder()

            report.AppendLine("RI DLL Loaded Diagnostic Report")
            report.AppendLine(New String("="c, 80))
            report.AppendLine("Created: " & DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture))
            report.AppendLine("App: " & AN & " for Word")
            report.AppendLine("Red Ink Version: " & Version)
            report.AppendLine("RDV: " & If(_context.RDV, ""))
            report.AppendLine("Machine: " & Environment.MachineName)
            report.AppendLine("User: " & Environment.UserName)
            report.AppendLine("OS Version: " & Environment.OSVersion.ToString())
            report.AppendLine(".NET Version: " & Environment.Version.ToString())
            report.AppendLine("64-bit OS: " & Environment.Is64BitOperatingSystem.ToString())
            report.AppendLine("64-bit Process: " & Environment.Is64BitProcess.ToString())
            report.AppendLine("Current Directory: " & SafeValue(Environment.CurrentDirectory))
            report.AppendLine("Base Directory: " & SafeValue(AppDomain.CurrentDomain.BaseDirectory))
            report.AppendLine("AppDomain Config File: " & SafeValue(AppDomain.CurrentDomain.SetupInformation.ConfigurationFile))
            report.AppendLine("API Debug Enabled: " & _context.INI_APIDebug.ToString())
            report.AppendLine()

            Try
                Dim currentProcess = System.Diagnostics.Process.GetCurrentProcess()
                report.AppendLine("Process Name: " & SafeValue(currentProcess.ProcessName))
                report.AppendLine("Process Id: " & currentProcess.Id.ToString(CultureInfo.InvariantCulture))
                Try
                    report.AppendLine("Process Path: " & SafeValue(currentProcess.MainModule.FileName))
                Catch ex As Exception
                    report.AppendLine("Process Path: <error: " & ex.GetType().FullName & ": " & ex.Message & ">")
                End Try
            Catch ex As Exception
                report.AppendLine("Process Info Error: " & ex.GetType().FullName & ": " & ex.Message)
            End Try

            report.AppendLine()
            report.AppendLine("CONFIGURATION")
            report.AppendLine(New String("-"c, 80))

            Try
                report.AppendLine("Active redink.ini Path: " & SafeValue(SharedMethods.GetActiveConfigFilePath(_context)))
            Catch ex As Exception
                report.AppendLine("Active redink.ini Path Error: " & ex.GetType().FullName & ": " & ex.Message)
            End Try

            report.AppendLine("INI_LogPath: " & SafeValue(_context.INI_LogPath))
            report.AppendLine("INI_UpdatePath: " & SafeValue(_context.INI_UpdatePath))
            report.AppendLine()

            report.AppendLine("KEY ASSEMBLIES")
            report.AppendLine(New String("-"c, 80))
            AppendAssemblyInfo(report, "ThisAddIn Assembly", Me.GetType().Assembly)
            AppendAssemblyInfo(report, "SharedLibrary Assembly", GetType(SharedMethods).Assembly)
            AppendAssemblyInfo(report, "Newtonsoft.Json / JToken Assembly", GetType(Newtonsoft.Json.Linq.JToken).Assembly)

            report.AppendLine()
            report.AppendLine("JTOKEN METHOD CHECK")
            report.AppendLine(New String("-"c, 80))

            Try
                Dim jTokenType As System.Type = GetType(Newtonsoft.Json.Linq.JToken)
                Dim formattingType As System.Type = GetType(Newtonsoft.Json.Formatting)
                Dim formattingMethod As System.Reflection.MethodInfo = jTokenType.GetMethod("ToString", New System.Type() {formattingType})

                report.AppendLine("JToken Type AssemblyQualifiedName: " & SafeValue(jTokenType.AssemblyQualifiedName))
                If formattingMethod Is Nothing Then
                    report.AppendLine("Reflection Lookup: JToken.ToString(Newtonsoft.Json.Formatting) = NOT FOUND")
                Else
                    report.AppendLine("Reflection Lookup: " & formattingMethod.ToString())
                End If
            Catch ex As Exception
                report.AppendLine("Reflection Lookup Error: " & ex.GetType().FullName & ": " & ex.Message)
            End Try

            report.AppendLine()
            report.AppendLine("RUNTIME PROBE")
            report.AppendLine(New String("-"c, 80))

            Try
                Dim probeToken As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JToken.Parse("{""x"":1}")
                Dim probeText As String = probeToken.ToString(Newtonsoft.Json.Formatting.Indented)

                report.AppendLine("Probe Result: SUCCESS")
                report.AppendLine("Probe Output:")
                report.AppendLine(probeText)
            Catch ex As Exception
                report.AppendLine("Probe Result: FAILED")
                report.AppendLine("Exception Type: " & ex.GetType().FullName)
                report.AppendLine("Exception Message: " & ex.Message)
                report.AppendLine("Stack Trace:")
                report.AppendLine(If(ex.StackTrace, ""))
            End Try

            report.AppendLine()
            report.AppendLine("LOADED ASSEMBLIES OF INTEREST")
            report.AppendLine(New String("-"c, 80))

            Try
                For Each loadedAssembly As System.Reflection.Assembly In AppDomain.CurrentDomain.GetAssemblies()
                    Dim assemblyName As String = ""
                    Try
                        assemblyName = loadedAssembly.GetName().Name
                    Catch
                    End Try

                    If String.Equals(assemblyName, "Newtonsoft.Json", StringComparison.OrdinalIgnoreCase) OrElse
                       String.Equals(assemblyName, "SharedLibrary", StringComparison.OrdinalIgnoreCase) OrElse
                       String.Equals(assemblyName, Me.GetType().Assembly.GetName().Name, StringComparison.OrdinalIgnoreCase) Then

                        AppendAssemblyInfo(report, "Loaded Assembly", loadedAssembly)
                        report.AppendLine()
                    End If
                Next
            Catch ex As Exception
                report.AppendLine("Loaded Assembly Scan Error: " & ex.GetType().FullName & ": " & ex.Message)
            End Try

            report.AppendLine("APP.CONFIG NEWTONSOFT SNIPPET")
            report.AppendLine(New String("-"c, 80))
            AppendConfigSnippet(report, AppDomain.CurrentDomain.SetupInformation.ConfigurationFile, "Newtonsoft.Json")

            report.AppendLine()
            report.AppendLine("DONE")
            report.AppendLine(New String("="c, 80))

            System.IO.File.WriteAllText(outputPath, report.ToString(), New System.Text.UTF8Encoding(False))
        Catch
            RecordOptionalStartupNotice("Cannot generate RI DLL load diagnostics due to an error.")
            ' Intentionally silent: diagnostics must never break startup.
        End Try
    End Sub

    Private Shared Sub AppendAssemblyInfo(report As System.Text.StringBuilder, title As String, assemblyValue As System.Reflection.Assembly)
        report.AppendLine(title & ":")

        If assemblyValue Is Nothing Then
            report.AppendLine("  <nothing>")
            Return
        End If

        Try
            report.AppendLine("  FullName: " & SafeValue(assemblyValue.FullName))
        Catch ex As Exception
            report.AppendLine("  FullName Error: " & ex.GetType().FullName & ": " & ex.Message)
        End Try

        Try
            report.AppendLine("  Location: " & SafeValue(assemblyValue.Location))
        Catch ex As Exception
            report.AppendLine("  Location Error: " & ex.GetType().FullName & ": " & ex.Message)
        End Try

        Try
            report.AppendLine("  ImageRuntimeVersion: " & SafeValue(assemblyValue.ImageRuntimeVersion))
        Catch ex As Exception
            report.AppendLine("  ImageRuntimeVersion Error: " & ex.GetType().FullName & ": " & ex.Message)
        End Try

        Try
            Dim fileVersion As String = ""
            If Not String.IsNullOrWhiteSpace(assemblyValue.Location) AndAlso System.IO.File.Exists(assemblyValue.Location) Then
                fileVersion = System.Diagnostics.FileVersionInfo.GetVersionInfo(assemblyValue.Location).FileVersion
            End If
            report.AppendLine("  FileVersion: " & SafeValue(fileVersion))
        Catch ex As Exception
            report.AppendLine("  FileVersion Error: " & ex.GetType().FullName & ": " & ex.Message)
        End Try
    End Sub

    Private Shared Sub AppendConfigSnippet(report As System.Text.StringBuilder, configPath As String, searchText As String)
        Try
            If String.IsNullOrWhiteSpace(configPath) Then
                report.AppendLine("<no config path>")
                Return
            End If

            report.AppendLine("Config Path: " & configPath)

            If Not System.IO.File.Exists(configPath) Then
                report.AppendLine("<config file not found>")
                Return
            End If

            Dim lines As String() = System.IO.File.ReadAllLines(configPath)
            Dim found As Boolean = False

            For i As Integer = 0 To lines.Length - 1
                If lines(i).IndexOf(searchText, StringComparison.OrdinalIgnoreCase) >= 0 Then
                    found = True
                    Dim startIndex As Integer = Math.Max(0, i - 3)
                    Dim endIndex As Integer = Math.Min(lines.Length - 1, i + 3)

                    For j As Integer = startIndex To endIndex
                        report.AppendLine((j + 1).ToString(CultureInfo.InvariantCulture).PadLeft(5) & ": " & lines(j))
                    Next

                    Exit For
                End If
            Next

            If Not found Then
                report.AppendLine("<search text not found in config>")
            End If
        Catch ex As Exception
            report.AppendLine("Config Snippet Error: " & ex.GetType().FullName & ": " & ex.Message)
        End Try
    End Sub

    Private Shared Function SafeValue(value As String) As String
        If String.IsNullOrWhiteSpace(value) Then Return "<empty>"
        Return value
    End Function


End Class


' =================================================================================================
' Red Ink for Word - Architecture Overview
'
' ROLE OF THIS FILE
'   ThisAddIn.vb is the Word VSTO composition root. It owns add-in startup/shutdown,
'   shared-context/config initialization, Word application event wiring, UI-thread
'   marshaling, update/warm-up work and host bridges into SharedLibrary. Feature logic
'   is deliberately split across the partial ThisAddIn.* files listed below.
'
' PRIMARY ARCHITECTURAL AREAS
'   - UI/commands: Ribbon1.vb, ThisAddIn.Menu.vb, Form1.vb, DiscussInky.vb,
'     WordWorkspaceForm.vb and the Commands.* partials.
'   - Document transformation: Processing.vb plus Comments, HTMLToWord,
'     FormatSaveAndRestore, SurgicalInsert, SearchGrounding, CompleteTables,
'     MarkupReview, Redactions, DocStyle, AssembleDocuments and translation modules.
'   - Tooling/agents: Processing.Tooling.vb and its Selection, PromptBuilding,
'     ToolExecution, ToolExecutionContext, ToolResponse, Tools, Sources, Memory,
'     M365, PythonExecute, Logging, Parameterhandling and UserRequestResolution partials;
'     ThisAddIn.AgentHost.vb implements the shared isolated sub-agent host contract.
'   - Retrieval/context: ContextSearch, FileRAG, KnowledgeRAG, KnowledgeStoreWiring,
'     WordSearchHelper, FindClause and FindHiddenPrompt.
'   - Word host bridge/helpers: WordDocHost implements shared Word document tools;
'     WordHelpers*, FileHelpers and Properties isolate Word/object-model utilities.
'   - Media/presentations: Slides*, TranslatePresentations, TalkToMe, TextToSpeech*,
'     Transcriptor and TranscriptionOptionsDialog.
'   - External/automation surfaces: BridgeSubs COM automation, MCPImporter, WebAgent,
'     WebExtension and SpecialServices.
'
' SHARED-LIBRARY BOUNDARY
'   Cross-host orchestration, agent/tool registries and sequencing, artifact delivery,
'   path policy, M365/knowledge services, LLM/HTTP/model selection, transcription engines,
'   configuration/licensing and common UI/utilities live in SharedLibrary. Word partials
'   should remain host adapters or Word-specific feature implementations rather than
'   duplicating those policies.
'
' EXECUTION FLOW
'   Word/VSTO event or UI command -> host command/processing layer -> optional shared
'   tooling/agent loop -> shared or Word-specific capability -> validated mutation/output
'   -> UI/final-response delivery. Async work returns to Word only through the host's
'   UI-thread marshaling boundary.
'
' MAINTENANCE HOTSPOTS
'   COM lifetime/UI-thread ownership; document/range mutation and formatting preservation;
'   tooling retry/finality/artifact invariants; external content and prompt boundaries;
'   file/path containment; automation/WebExtension surfaces; and third-party service calls.
' =================================================================================================
