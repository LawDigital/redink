' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.vb
' Purpose:
'   Main Excel VSTO add-in entry point. Owns startup/shutdown, configuration
'   initialization, feature setup, and the host-level Excel add-in lifecycle.
'
' Architecture:
'   Root partial ThisAddIn lifecycle module for the Excel host. It initializes shared
'   configuration and add-in features, while worksheet processing, commands, helpers,
'   analysis, panes, and file workflows are implemented in the other ThisAddIn.* files.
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
'
' Licenses of Red Ink and of third-party components and further legal terms/notices are available in the installation folder and via https://redink.ai.
'
' Documentation for developers: See at the end of this file, throughout the code and the manual (https://redink.ai).

Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports Microsoft.Office.Tools.Ribbon
Imports SharedLibrary.SharedLibrary

Module ModuleGetAsyncKeyState

    <DllImport("user32.dll", CharSet:=CharSet.Auto, SetLastError:=True)>
    Public Function GetAsyncKeyState(ByVal vKey As Integer) As Short
    End Function

End Module

Partial Public Class ThisAddIn

    ' Hardcoded config values

    Public Shared Version As String = "V.010127" & SharedMethods.VersionQualifier

    Public Const AN As String = "Red Ink"
    Public Const AN2 As String = "redink"
    Public Const AN5 As String = "RI"

    Private Const ShortenPercent As Integer = 20
    Private Const TextPrefix As String = "TextOnly:"
    Private Const TextPrefix2 As String = "Text:"
    Private Const BatchPrefix As String = "Batch:"
    Private Const CellByCellPrefix As String = "CellByCell:"
    Private Const CellByCellPrefix2 As String = "CBC:"
    Private Const PurePrefix As String = "Pure:"
    Private Const PanePrefix As String = "Pane:"
    Private Const BubblesPrefix As String = "Bubbles:"
    Private Const ExtTrigger As String = "{doc}"
    Private Const ExtDirTrigger As String = "{dir}"
    Private Const ExtTriggerFixed As String = "{[path]}"
    Private Const ExtWSTrigger As String = "(addws)"
    Private Const ObjectTrigger As String = "(file)"
    Private Const ObjectTrigger2 As String = "(clip)"
    Private Const ColorTrigger As String = "(color)"
    Private Const NoFormulasTrigger As String = "(noformulas)"
    Private Const KBTrigger As String = "(kb)"
    Private Const RIMenu = AN
    Private Const MinHelperVersion = 1  ' Minimum version of the helper file that is required
    Public Const LargeWorksheetSize As Integer = 2500

    Public RemoveMenu As Boolean = False  ' Legacy: If true, the old context menu will be removed (Gen1)

    ' Publicly declared variables so that InterpolateAtRuntime can access them; case-sensitive

    Public TranslateLanguage As String
    Public OutputLanguage As String
    Public FormulaInstruction As String
    Public Dictionary As String = ""
    Public FileNameBody As String
    Public FileDate As String
    Public CurrentDate As String = "(Current Date: " & DateTime.Now.ToString("dd-MMM-yyyy", CultureInfo.GetCultureInfo("en-US")) & ")"
    Public ShortenLength As Double
    Public SummaryLength As Integer
    Public OtherPrompt As String = ""
    Public Separator As String = ""
    Public LineNumber As Integer = 0
    Public Context As String
    Public SysPrompt As String
    Public OldParty, NewParty As String
    Public SelectedText As String

    Public Shared DragDropFormLabel As String = ""
    Public Shared DragDropFormFilter As String = ""

    Public Shared allowedExtensions As System.Collections.Generic.HashSet(Of System.String) =
                        New System.Collections.Generic.HashSet(Of System.String)(
                            New System.String() {".txt", ".ini", ".csv", ".log", ".json", ".xml", ".html", ".htm", ".rtf", ".doc", ".docx", ".pdf"},
                            System.StringComparer.OrdinalIgnoreCase
                        )

    Public Structure CellState
        Public WorksheetName As String
        Public CellAddress As String
        Public OldValue As Object
        Public OldNumberFormat As System.String
        Public HadFormula As Boolean
        Public OldFormula As String
        Friend Layout As ChatLayout
        Friend ChatSheet As Microsoft.Office.Interop.Excel.Worksheet
        Friend CommandBook As Microsoft.Office.Interop.Excel.Workbook
        Friend OriginalFormula2 As System.String
        Friend OldHorizontal As System.Object
        Friend OldVertical As System.Object
    End Structure

    Public Shared undoStates As New List(Of CellState)

    Private Shared _uiContext As SynchronizationContext
    Private Shared _uiThreadId As System.Int32
    Private Shared _uiScheduler As TaskScheduler
    Private mainThreadControl As New System.Windows.Forms.Control()

    Private Shared Function EnsureUIThread() As Global.SharedLibrary.SharedLibrary.OfficeUiThreadAwaitable
        ' Await posts the continuation itself; a posted no-op Task cannot switch an MTA caller.
        Return New Global.SharedLibrary.SharedLibrary.OfficeUiThreadAwaitable(
            _uiContext, _uiThreadId, Globals.ThisAddIn.HostWindowLifetimeToken)
    End Function

    Private chatForm As frmAIChat

    Private automationObject As BridgeSubs

    Protected Overrides Function RequestComAddInAutomationService() As Object
        If automationObject Is Nothing Then
            automationObject = New BridgeSubs()
        End If
        Return automationObject
    End Function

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
        Try
            InitializeOfficeHost()
            Try
                AddHandler Me.Application.SheetBeforeDoubleClick, AddressOf DirectoryLinkDoubleClick
                AddHandler Me.Application.WorkbookBeforeClose, AddressOf DirectoryWorkbookBeforeClose
                AddHandler Me.Application.WorkbookBeforeSave, AddressOf DirectoryWorkbookBeforeSave
                directorySaveEvents = True
            Catch hookFailure As System.Exception
                System.Diagnostics.Trace.TraceWarning("Analyze TXT double-click fallback unavailable. " & hookFailure.Message)
            End Try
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
                "RedInk Excel Add-in",
                Me.GetType().Assembly,
                My.Settings.CrashLog,
                True,
                RDV)
        Catch
        End Try

        ' Necessary for Update Handler to work correctly

        ' 1) Force the creation of the Control's handle on the Office UI thread
        Dim dummy = mainThreadControl.Handle

        ' 2) Capture synchronization context & scheduler exactly once.
        _uiThreadId = System.Threading.Thread.CurrentThread.ManagedThreadId
        _uiContext = Global.SharedLibrary.SharedLibrary.SharedMethods.CaptureOfficeUiContext()
        _uiScheduler = TaskScheduler.FromCurrentSynchronizationContext()
        Global.SharedLibrary.SharedLibrary.LogWindow.InitializeUiDispatcher(_uiContext, _hostModelessWindows)

        ' 3) Give that Control to the UpdateHandler so it can Invoke on it
        UpdateHandler.MainControl = mainThreadControl

        ' 4) Capture the host window’s HWND.
        Dim hwnd As IntPtr = New IntPtr(CInt(Me.Application.Hwnd))
        SharedMethods.InitializeHostWindow("XLMAIN", hwnd)
        UpdateHandler.HostHandle = hwnd

        ' Other startup tasks

        SharedMethods.Initialize(Me.CustomTaskPanes)

        Try
            If System.Threading.SynchronizationContext.Current Is Nothing Then
                System.Threading.SynchronizationContext.SetSynchronizationContext(
                    New System.Windows.Forms.WindowsFormsSynchronizationContext())
            End If

            Using anchor As New System.Windows.Forms.Control()
                Dim h = anchor.Handle
            End Using

            SharedLibrary.SharedLibrary.SharedMethods.CleanupReusableLegacyWebView2Folders()
            SharedLibrary.Agents.WebView2JsSandbox.Initialize(
                System.Threading.SynchronizationContext.Current)

            Dim orphanedWebView2Profiles =
                SharedLibrary.SharedLibrary.SharedMethods.CaptureOrphanedWebView2ProfileCleanupCandidates()
            System.Threading.Tasks.Task.Run(
                Sub()
                    Try
                        SharedLibrary.SharedLibrary.SharedMethods.CleanupOrphanedWebView2ProfileCandidates(
                            orphanedWebView2Profiles)
                    Catch ex As System.Exception
                        System.Diagnostics.Debug.WriteLine(
                            "[PERF] Excel background WebView2 profile cleanup failed: " & ex.Message)
                    End Try
                End Sub)
        Catch
            ' URL import will report "sandbox_uninitialized" if this failed.
        End Try

        StartOfficeConfiguration("Excel", AddressOf CompleteOfficeStartup)
    End Sub

    Private Sub CompleteOfficeStartup()
        Dim startupTimings As New System.Collections.Generic.List(Of String)()
        Dim totalStartupStopwatch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Try
            InitializeAddInFeatures(startupTimings)
        Finally
            totalStartupStopwatch.Stop()
            If _context IsNot Nothing AndAlso _context.INI_APIDebug Then
                startupTimings.Add(
                    "ThisAddIn_Startup.total=" &
                    totalStartupStopwatch.ElapsedMilliseconds.ToString(System.Globalization.CultureInfo.InvariantCulture) &
                    " ms; uiThread=" &
                    (System.Threading.SynchronizationContext.Current Is _uiContext).ToString())
                QueueExcelStartupTimingSnapshot(startupTimings)
            End If
        End Try
    End Sub

    Private Const startupCounterHostId As System.String = "EX"
    Private licenseCounterReporter As System.IDisposable

    Private Sub QuitOfficeForUpdate()
        Dim excelApp = DirectCast(Me.Application, Microsoft.Office.Interop.Excel._Application)
        If Not excelApp.DisplayAlerts Then Throw New System.InvalidOperationException("Excel has disabled save prompts.")
        excelApp.Quit()
    End Sub

    Private Sub ThisAddIn_Shutdown() Handles Me.Shutdown
        startupStopping = True
        Try
            directorySaveEvents = False
            pendingDirectoryBases.Clear()
            RemoveHandler Me.Application.WorkbookBeforeSave, AddressOf DirectoryWorkbookBeforeSave
            RemoveHandler Me.Application.WorkbookBeforeClose, AddressOf DirectoryWorkbookBeforeClose
            RemoveHandler Me.Application.SheetBeforeDoubleClick, AddressOf DirectoryLinkDoubleClick
        Catch hookFailure As System.Exception
            System.Diagnostics.Trace.TraceWarning("Analyze TXT double-click fallback cleanup. " & hookFailure.Message)
        End Try
        UpdateHandler.RestartOfficeAfterUpdate = Nothing
        System.Threading.Volatile.Write(startupAvailable, False)
        If licenseCounterReporter IsNot Nothing Then
            licenseCounterReporter.Dispose()
            licenseCounterReporter = Nothing
        End If
        CloseHostModelessWindows()
        Try
            RiCrashLogger.Shutdown("ThisAddIn_Shutdown was called.")
        Catch
        End Try
        RemoveOldContextMenu()
    End Sub

    Public Sub InitializeAddInFeatures(Optional startupTimings As System.Collections.Generic.List(Of String) = Nothing)
        If Not StartupCommandsAvailable Then Return


        ' Reconcile the persisted CrashLog switch with the INI parameter. Any change
        ' takes effect on the next host launch (the INI is read after ThisAddIn_Startup).
        MeasureExcelStartupStep(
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

        ' Restore the previously selected primary model (if multi-model is configured)
        MeasureExcelStartupStep(
            "PrimaryModel.restore",
            Sub()
                If _context.INIloaded Then
                    Try
                        Dim saved = PrimaryModelManager.LoadSavedModelNumber()
                        If PrimaryModelManager.GetAvailableModels().Count > 0 Then
                            ' Try saved selection first; fall back to model 1 if it no longer exists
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

        MeasureExcelStartupStep("ContextMenu", Sub() AddContextMenu(), startupTimings)

        ' License counting must not depend on successful model setup.
        If _context IsNot Nothing Then
            MeasureExcelStartupStep(
                "LicenseCounter",
                Sub()
                    If licenseCounterReporter IsNot Nothing Then licenseCounterReporter.Dispose()
                    licenseCounterReporter = Global.SharedLibrary.SharedLibrary.SharedMethods.StartLicenseCounterReporting(_context, "EX")
                End Sub,
                startupTimings)
        End If

        MeasureExcelStartupStep(
            "UpdateCheck.schedule",
            Sub() UpdateHandler.PeriodicCheckForUpdates(INI_UpdateCheckInterval, RDV, INI_UpdatePath, _context, CreateStartupUpdateReview()),
            startupTimings)

        ' Initialize model menu buttons on the ribbon
        MeasureExcelStartupStep(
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

        ' Pre-warm the model INI parse and decrypted-API-key caches off the UI thread so the
        ' first model-list build (e.g. opening the local chat) is not blocked by decryption.
        MeasureExcelStartupStep("ModelWarmup.schedule", Sub() QueueModelDecryptWarmup(), startupTimings)

    End Sub

    ''' <summary>
    ''' Primes context-independent model/tool INI parsing and the decrypted-API-key cache off the
    ''' Excel UI thread. The on-demand paths remain authoritative and retry on failure. No Office
    ''' COM or WinForms objects are touched by the background task.
    ''' </summary>
    Private Sub QueueModelDecryptWarmup()
        Try
            Dim alternateModelPath As String = SharedMethods.ExpandEnvironmentVariables(If(INI_AlternateModelPath, ""))
            Dim specialServicePath As String = SharedMethods.ExpandEnvironmentVariables(If(INI_SpecialServicePath, ""))

            System.Threading.Tasks.Task.Run(
                Sub()
                    Dim stopwatch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
                    Try
                        SharedMethods.WarmAlternativeModelsCache(alternateModelPath)
                        SharedMethods.WarmAlternativeModelsCache(specialServicePath)
                        SharedMethods.WarmAlternativeModelsDecryptCache(alternateModelPath, _context)
                        SharedMethods.WarmAlternativeModelsDecryptCache(specialServicePath, _context)
                    Catch ex As System.Exception
                        System.Diagnostics.Debug.WriteLine("[PERF] Excel startup warm-up failed: " & ex.Message)
                    Finally
                        stopwatch.Stop()
                        PerformanceLogger.LogDuration(
                            _context,
                            "Warmup",
                            "ModelDecrypt",
                            stopwatch.ElapsedMilliseconds,
                            hostName:="Excel")
                    End Try
                End Sub)
        Catch ex As System.Exception
            ' Non-fatal. Each on-demand path performs the same work if the cache is cold.
        End Try
    End Sub

    Private Sub MeasureExcelStartupStep(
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
                    (System.Threading.SynchronizationContext.Current Is _uiContext).ToString()
                If timings IsNot Nothing Then timings.Add(entry)
            End If
        End Try
    End Sub

    Private Sub QueueExcelStartupTimingSnapshot(timings As System.Collections.Generic.List(Of String))
        PerformanceLogger.LogStartupSnapshot(_context, "Excel", Version, timings)
    End Sub

    ' Bridge to SharedLibrary

    Public Sub InitializeConfig(FirstTime As Boolean, Reload As Boolean)
        If Not StartupCommandsAvailable Then Return
        _context.InitialConfigFailed = False
        _context.RDV = "Excel (" & Version & ")"
        SharedMethods.InitializeConfig(_context, FirstTime, Reload)
        SharedMethods.RegisterDictationHost(_context)
    End Sub
    Private Function INIValuesMissing() As Boolean
        If Not StartupCommandsAvailable Then Return True
        Return SharedMethods.INIValuesMissing(_context)
    End Function
    Public Shared Async Function PostCorrection(inputText As String, Optional ByVal UseSecondAPI As Boolean = False) As Task(Of String)
        Return Await SharedMethods.PostCorrection(_context, inputText, UseSecondAPI)
    End Function
    Public Shared Async Function LLM(ByVal promptSystem As String, ByVal promptUser As String, Optional ByVal Model As String = "", Optional ByVal Temperature As String = "", Optional ByVal Timeout As Long = 0, Optional ByVal UseSecondAPI As Boolean = False, Optional ByVal Hidesplash As Boolean = True, Optional ByVal AddUserPrompt As String = "", Optional ByVal FileObject As String = "") As Task(Of String)
        Dim Response = Await SharedMethods.LLM(_context, promptSystem, promptUser, Model, Temperature, Timeout, UseSecondAPI, Hidesplash, AddUserPrompt, FileObject)
        Await EnsureUIThread()
        Return Response
    End Function
    Private Sub ShowSettingsWindow(Settings As Dictionary(Of String, String), SettingsTips As Dictionary(Of String, String))
        SharedMethods.ShowSettingsWindow(Settings, SettingsTips, _context)
    End Sub
    Private Function ShowPromptSelector(filePath As String, filepathlocal As String, enableMarkup As Boolean, enableBubbles As Boolean) As (String, Boolean, Boolean, Boolean)
        Return SharedMethods.ShowPromptSelector(filePath, filepathlocal, enableMarkup, enableBubbles, _context)
    End Function


    Public Shared Sub SelectModel(modelNumber As Integer)
        Try
            If PrimaryModelManager.SelectModel(_context, modelNumber) Then
                Try
                    If Globals.Ribbons.Ribbon1 IsNot Nothing Then
                        Globals.Ribbons.Ribbon1.UpdateModelsMenu()
                    End If
                Catch
                    ' non-critical
                End Try
            Else
                SharedMethods.ShowCustomMessageBox($"Model {modelNumber} is not configured.")
            End If
        Catch ex As Exception
            SharedMethods.ShowCustomMessageBox($"Error switching model: {ex.Message}")
        End Try
    End Sub


End Class


' =================================================================================================
' Red Ink for Excel - Architecture Overview
'
' ROLE OF THIS FILE
'   ThisAddIn.vb is the Excel VSTO composition root. It owns startup/shutdown, shared
'   configuration/context initialization, UI-thread marshaling, update checks and the
'   host bridge to shared LLM/model services. Worksheet/business features live in the
'   other partial ThisAddIn.* files.
'
' PRIMARY ARCHITECTURAL AREAS
'   - UI/commands: Ribbon1.vb, Form1.vb, DragDropForm.vb, MenuContext and Pane.
'   - Processing: ThisAddIn.Processing.vb orchestrates transformations; the
'     Processing.InsertIntoWorksheet partial performs controlled worksheet writes.
'   - Excel data helpers: ExcelHelpers handles range/cell/formula concerns; CSVAnalyzer
'     and DirectoryAnalyzer analyze external data; FactExtractor bridges structured fact
'     extraction; FileHelpers/Helpers/Properties provide host utilities and state.
'   - File operations: FileRenamer and related helpers implement explicit file workflows.
'   - Automation: BridgeSubs exposes the bounded COM automation surface used by approved
'     external/VBA callers.
'
' SHARED-LIBRARY BOUNDARY
'   Configuration/licensing, LLM/HTTP/model selection, common text handling, knowledge/
'   M365 services, agent/tool infrastructure and shared UI/utilities belong in
'   SharedLibrary. Excel code should remain focused on workbook/range semantics and host UI.
'
' EXECUTION FLOW
'   Excel/VSTO event or Ribbon/context command -> Commands/Processing -> shared LLM or
'   host helper -> controlled range/workbook update -> UI result. Long-running work must
'   avoid blocking Excel and marshal workbook/UI mutations back to the Excel UI thread.
'
' MAINTENANCE HOTSPOTS
'   COM object lifetime and UI-thread ownership; formula/value distinction and formula
'   injection; range-size/resource limits; undo/state restoration; file/path validation;
'   external/VBA automation inputs; and keeping cross-host policy in SharedLibrary.
' =================================================================================================
