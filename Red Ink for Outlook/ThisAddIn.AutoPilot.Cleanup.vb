' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ThisAddIn.AutoPilot.Cleanup.vb
' Purpose:
'   Inky AutoPilot retention cleanup for Outlook.
'   Automatically deletes AutoPilot-processed mail threads after a configured
'   number of hours, including items already moved to Deleted Items.
'
' Architecture:
'  - Uses hidden MAPI properties to group an incoming mail with all AutoPilot
'    replies and follow-up notices.
'  - Starts the retention clock only after a substantive reply is sent.
'  - Schedules one cleanup at 01:00 local time per day while AutoPilot is running.
'  - Scans mailbox folders and Deleted Items to remove expired tagged items.
'  - Keeps Outlook COM access on the UI thread via `SwitchToUi`.
'
' Retention Model:
'  - `AutoDeleteAfterHours = 0` disables mail deletion; nightly file retention still runs.
'  - When enabled, the original mail and all AutoPilot replies in the same group
'    are eligible for deletion after the configured retention window.
'  - Cleanup includes normal folders and Deleted Items.
'
' Security & Reliability:
'  - Deletion uses cleanup metadata; bounded legacy repair requires verified ownership.
'  - Active queue/approval groups and transmission folders are protected.
'  - EntryID and subject text never authorize deletion.
'  - The cleanup process is best-effort and fail-safe.
'  - COM objects are released after use to avoid Outlook resource leaks.
' =============================================================================

Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.Globalization
Imports System.Linq
Imports System.Runtime.InteropServices
Imports System.Threading
Imports System.Threading.Tasks
Imports Microsoft.Office.Interop.Outlook

Partial Public Class ThisAddIn

    Private Const AP_CleanupGroupIdProperty As String =
        "http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-RedInk-AutoDeleteGroupId"
    Private Const AP_CleanupEligibleProperty As String =
        "http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-RedInk-AutoDeleteEligible"
    Private Const AP_CleanupAnsweredUtcProperty As String =
        "http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-RedInk-AutoDeleteAnsweredUtc"
    Private Const AP_CleanupDeleteAfterUtcProperty As String =
        "http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-RedInk-AutoDeleteAfterUtc"

    Private Const AP_AutoDeleteLocalHour As System.Int32 = 1
    Private Const AP_AutoDeleteStartWindowMinutes As System.Int32 = 5
    Private ReadOnly _apAutoDeleteTimerLock As New System.Object()
    Private _apAutoDeleteTimerGeneration As System.Int32
    Private _apAutoDeleteLastRunLocalDate As System.DateTime = System.DateTime.MinValue

    Private Const AP_AutoDeleteUiYieldItemInterval As Integer = 100
    Private Const AP_AutoDeleteUiYieldFolderInterval As Integer = 10
    Private Const AP_AutoDeleteProgressItemInterval As Integer = 500
    Private Const AP_AutoDeleteProgressFolderInterval As Integer = 25
    Private Const AP_AutoDeleteDiagnosticRejectLogLimit As Integer = 20
    Private Const AP_AutoDeleteDiagnosticErrorLogLimit As Integer = 20

    Private _apAutoDeleteTimer As System.Threading.Timer = Nothing
    Private _apAutoDeleteCheckRunning As Integer = 0
    Private _apNightlyMaintenanceRunning As System.Int32 = 0
    Private _apAutoDeleteDiagnosticRejectLogCount As Integer = 0
    Private _apAutoDeleteDiagnosticErrorLogCount As Integer = 0
    Private _apAutoDeleteProtectedGroups As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
    Private _apAutoDeleteSendingAddresses As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)

    Private Structure AutoDeleteCleanupStats
        Public ScannedCount As Integer
        Public Examined, ProtectedCount, Unrecognized, NotDue As System.Int32
        Public DeletedCount As Integer
        Public ErrorCount As Integer
        Public FolderCount As Integer
        Public LastProgressLogScannedCount As Integer
        Public LastProgressLogFolderCount As Integer
    End Structure

    ' Calendar scheduling, not a 24-hour period: UTC offset changes must not shift 01:00.
    Friend Shared Function GetNextAutoDeleteDelay(nowUtc As System.DateTime,
                                                 zone As System.TimeZoneInfo) As System.TimeSpan
        Dim localNow As System.DateTime = System.TimeZoneInfo.ConvertTimeFromUtc(nowUtc, zone)
        Dim nextLocal As System.DateTime = System.DateTime.SpecifyKind(
            localNow.Date.AddHours(AP_AutoDeleteLocalHour), System.DateTimeKind.Unspecified)
        If nextLocal <= localNow Then nextLocal = nextLocal.AddDays(1)
        ' A timezone with a skipped 01:00 gets no catch-up run at another local hour.
        While zone.IsInvalidTime(nextLocal)
            nextLocal = nextLocal.AddDays(1)
        End While
        Return System.TimeZoneInfo.ConvertTimeToUtc(nextLocal, zone) - nowUtc
    End Function

    Friend Sub StartAutoDeleteTimer()
        StopAutoDeleteTimer()
        If _apConfig Is Nothing Then Return

        SyncLock _apAutoDeleteTimerLock
            _apAutoDeleteTimer = New System.Threading.Timer(
                AddressOf AutoDeleteTimerCallback, _apAutoDeleteTimerGeneration,
                System.Threading.Timeout.InfiniteTimeSpan, System.Threading.Timeout.InfiniteTimeSpan)
            _apAutoDeleteTimer.Change(GetNextAutoDeleteDelay(System.DateTime.UtcNow, System.TimeZoneInfo.Local),
                                      System.Threading.Timeout.InfiniteTimeSpan)
        End SyncLock
        ApDashboardLog($"🗑 AutoPilot maintenance scheduled daily at 01:00 local time: mail deletion ({_apConfig.AutoDeleteAfterHours}h; 0 = disabled), then file retention purge; no startup or daytime catch-up run.", "info")
    End Sub

    Friend Sub StopAutoDeleteTimer()
        SyncLock _apAutoDeleteTimerLock
            _apAutoDeleteTimerGeneration += 1
            Try : _apAutoDeleteTimer?.Dispose() : Catch : End Try
            _apAutoDeleteTimer = Nothing
        End SyncLock
    End Sub

    Private Async Sub AutoDeleteTimerCallback(state As System.Object)
        Dim generation As System.Int32 = System.Convert.ToInt32(state, System.Globalization.CultureInfo.InvariantCulture)
        Dim ct As System.Threading.CancellationToken
        Dim ownsMaintenance As System.Boolean = False
        Try
            SyncLock _apAutoDeleteTimerLock
                If generation <> _apAutoDeleteTimerGeneration OrElse _apAutoDeleteTimer Is Nothing OrElse
                   Not _apActive OrElse IsAutoPilotDrainRequested() OrElse _apCts Is Nothing OrElse _apCts.IsCancellationRequested Then Return
                ct = _apCts.Token
                Dim localNow As System.DateTime = System.DateTime.Now
                Dim start As System.DateTime = localNow.Date.AddHours(AP_AutoDeleteLocalHour)
                ' A resumed/suspended process must not perform last night's sweep during the day.
                If localNow < start OrElse localNow >= start.AddMinutes(AP_AutoDeleteStartWindowMinutes) OrElse
                   _apAutoDeleteLastRunLocalDate >= localNow.Date Then Return
                If System.Threading.Interlocked.CompareExchange(_apAutoDeleteCheckRunning, 0, 0) <> 0 Then Return
                If System.Threading.Interlocked.CompareExchange(_apNightlyMaintenanceRunning, 1, 0) <> 0 Then Return
                ownsMaintenance = True
                _apAutoDeleteLastRunLocalDate = localNow.Date
            End SyncLock
            Await RunAutoDeleteCleanupAsync(ct, "daily 01:00")
            ct.ThrowIfCancellationRequested()
            If _apActive AndAlso Not IsAutoPilotDrainRequested() Then RunAutoPilotNightlyFilePurge(ct)
        Catch ex As System.OperationCanceledException
            ' Expected during shutdown.
        Catch ex As System.Exception
            ApDashboardLog($"🗑 Auto-delete timer error: {ex.Message}", "warn")
        Finally
            If ownsMaintenance Then System.Threading.Interlocked.Exchange(_apNightlyMaintenanceRunning, 0)
            SyncLock _apAutoDeleteTimerLock
                If generation = _apAutoDeleteTimerGeneration AndAlso _apAutoDeleteTimer IsNot Nothing AndAlso _apActive Then
                    Try
                        _apAutoDeleteTimer.Change(GetNextAutoDeleteDelay(System.DateTime.UtcNow, System.TimeZoneInfo.Local),
                                                  System.Threading.Timeout.InfiniteTimeSpan)
                    Catch ex As System.Exception
                        ApDashboardLog($"🗑 Auto-delete scheduling error: {ex.Message}", "warn")
                    End Try
                End If
            End SyncLock
        End Try
    End Sub

    ' Bulk retention is maintenance, never a startup/per-message side effect.
    ' Do not race active mail/scheduler work, scan maintenance or diagnostic file readers.
    Private Sub RunAutoPilotNightlyFilePurge(ct As System.Threading.CancellationToken)
        If ct.IsCancellationRequested OrElse Not _apActive OrElse IsAutoPilotDrainRequested() Then Return
        If Not _apProcessingSemaphore.Wait(0) Then
            ApDashboardLog("🗂 Nightly file purge skipped: an active job owns the files; next attempt is tomorrow at 01:00.", "step")
            Return
        End If
        Dim ownsScan As System.Boolean = False
        Dim ownsDiagnostics As System.Boolean = False
        Dim ownsCoaching As System.Boolean = False
        Dim ownsDeletion As System.Boolean = False
        Try
            ownsScan = System.Threading.Interlocked.CompareExchange(_scanSweepRunning, 1, 0) = 0
            If ownsScan Then ownsDiagnostics = System.Threading.Interlocked.CompareExchange(_apLogDiagnosticsRunning, 1, 0) = 0
            If ownsDiagnostics Then ownsCoaching = System.Threading.Interlocked.CompareExchange(_apPromptCoachingRunning, 1, 0) = 0
            If ownsCoaching Then ownsDeletion = System.Threading.Interlocked.CompareExchange(_apAutoDeleteCheckRunning, 1, 0) = 0
            If Not ownsScan OrElse Not ownsDiagnostics OrElse Not ownsCoaching OrElse Not ownsDeletion Then
                ApDashboardLog("🗂 Nightly file purge skipped: scan, diagnostics or mail deletion is active; next attempt is tomorrow at 01:00.", "step")
                Return
            End If
            ct.ThrowIfCancellationRequested()
            If IsAutoPilotDrainRequested() OrElse Not _apActive Then Return
            ApDashboardLog("🗂 AutoPilot nightly file purge started after the mail-deletion pass.", "info")
            PurgeExpiredThreadRetention()
            ct.ThrowIfCancellationRequested()
            Dim archiveDirectory As System.String = System.IO.Path.Combine(
                System.Environment.GetFolderPath(System.Environment.SpecialFolder.ApplicationData), "RedInk", "autopilot-logs")
            If System.IO.Directory.Exists(archiveDirectory) Then PruneAutoPilotToolingLogArchives(archiveDirectory, AP_ToolingLogArchiveRetentionCount)
            ct.ThrowIfCancellationRequested()
            PurgeAutoPilotLogDiagnosticsCacheWhenDisabled()
            CleanupAutoPilotLogDiagnosticResults()
            CleanupAutoPilotPromptCoaching()
            ct.ThrowIfCancellationRequested()
            If _apConfig IsNot Nothing AndAlso _apConfig.EnableScheduler Then SchedulerPurgeOrphanDirectories()
            ApDashboardLog("🗂 AutoPilot nightly file purge finished.", "info")
        Finally
            If ownsDeletion Then System.Threading.Interlocked.Exchange(_apAutoDeleteCheckRunning, 0)
            If ownsCoaching Then System.Threading.Interlocked.Exchange(_apPromptCoachingRunning, 0)
            If ownsDiagnostics Then System.Threading.Interlocked.Exchange(_apLogDiagnosticsRunning, 0)
            If ownsScan Then System.Threading.Interlocked.Exchange(_scanSweepRunning, 0)
            _apProcessingSemaphore.Release()
        End Try
    End Sub

    Friend Async Function RunAutoDeleteCleanupAsync(ct As CancellationToken,
                                                    Optional trigger As String = "manual") As Task
        If _apConfig Is Nothing OrElse _apConfig.AutoDeleteAfterHours <= 0 Then Return

        If Interlocked.CompareExchange(_apAutoDeleteCheckRunning, 1, 0) <> 0 Then
            ApDashboardLog($"🗑 Auto-delete cleanup already running — skipped duplicate {trigger} request.", "step")
            Return
        End If

        Dim nowUtc = DateTime.UtcNow
        Dim pass1 As AutoDeleteCleanupStats
        Dim pass2 As AutoDeleteCleanupStats
        Dim sw = Stopwatch.StartNew()

        Dim outcome As System.String = "running"
        RecordCleanupEvidence(nowUtc, outcome, pass1, pass2)
        _apAutoDeleteDiagnosticRejectLogCount = 0
        _apAutoDeleteDiagnosticErrorLogCount = 0

        Try
            ApDashboardLog($"🗑 Auto-delete cleanup started ({trigger}).", "info")

            ThrowIfAutoDeleteCancelled(ct)
            Await SwitchToUi(
                Sub()
                    CaptureAutoDeleteWorkProtection()
                    pass1 = DeleteExpiredAutoPilotItemsOutsideDeletedItems(ct, nowUtc)
                End Sub)

            ApDashboardLog(
                $"🗑 Auto-delete mailbox folders pass: {pass1.DeletedCount} item(s) removed, {pass1.ErrorCount} error(s), {pass1.ScannedCount} candidate item(s) matched across {pass1.FolderCount} folder(s).",
                If(pass1.ErrorCount > 0, "warn", "step"))

            ThrowIfAutoDeleteCancelled(ct)
            Await SwitchToUi(
                Sub()
                    pass2 = DeleteExpiredAutoPilotItemsInsideDeletedItems(ct, nowUtc)
                End Sub)

            ApDashboardLog(
                $"🗑 Auto-delete Deleted Items pass: {pass2.DeletedCount} item(s) removed, {pass2.ErrorCount} error(s), {pass2.ScannedCount} candidate item(s) matched across {pass2.FolderCount} folder(s).",
                If(pass2.ErrorCount > 0, "warn", "step"))

            Dim totalDeleted = pass1.DeletedCount + pass2.DeletedCount
            Dim totalErrors = pass1.ErrorCount + pass2.ErrorCount
            Dim totalScanned = pass1.ScannedCount + pass2.ScannedCount
            Dim totalFolders = pass1.FolderCount + pass2.FolderCount

            If totalScanned = 0 Then
                ApDashboardLog(
                    "🗑 Auto-delete found no eligible mails with cleanup metadata. Recognized legacy AutoPilot mails are repaired when a reliable retention basis exists; unrecognized mail and active work remain protected.",
                    "step")
            End If

            ApDashboardLog(
                $"🗑 Auto-delete cleanup finished in {sw.Elapsed.TotalSeconds:F1}s: {totalDeleted} item(s) removed, {totalErrors} error(s), {totalScanned} candidate item(s) matched across {totalFolders} folder(s).",
                If(totalErrors > 0, "warn", "info"))
            outcome = "completed"
        Catch ex As OperationCanceledException
            outcome = "cancelled"
            ApDashboardLog("🗑 Auto-delete cleanup cancelled.", "step")
        Catch ex As System.Exception
            outcome = "failed"
            ApDashboardLog($"🗑 Auto-delete cleanup error: {ex.Message}", "warn")
        Finally
            RecordCleanupEvidence(nowUtc, outcome, pass1, pass2)
            sw.Stop()
            Interlocked.Exchange(_apAutoDeleteCheckRunning, 0)
        End Try
    End Function

    Private Shared Sub RecordCleanupEvidence(started As System.DateTime, outcome As System.String,
                                             mailbox As AutoDeleteCleanupStats, bin As AutoDeleteCleanupStats)
        Try
            Dim root = GetAutoPilotLogDiagnosticsRootDirectory()
            If root.Length = 0 Then Return
            Dim path = System.IO.Path.Combine(root, "last-cleanup.txt")
            Dim lines As New System.Collections.Generic.List(Of System.String) From {
                "startUtc=" & started.ToString("yyyyMMddTHHmmssZ", System.Globalization.CultureInfo.InvariantCulture) & " status=" & outcome}
            For Each pass In {mailbox, bin}
                lines.Add(System.FormattableString.Invariant($"folders={pass.FolderCount} examined={pass.Examined} protected={pass.ProtectedCount} unrecognized={pass.Unrecognized} notDue={pass.NotDue} eligible={pass.ScannedCount} deleted={pass.DeletedCount} errors={pass.ErrorCount}"))
            Next
            SyncLock _apLogDiagnosticsFsSync
                System.IO.Directory.CreateDirectory(root)
                System.IO.File.WriteAllLines(path & ".tmp", lines)
                If System.IO.File.Exists(path) Then
                    System.IO.File.Replace(path & ".tmp", path, Nothing)
                Else
                    System.IO.File.Move(path & ".tmp", path)
                End If
            End SyncLock
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("Cleanup diagnostics unavailable: " & ex.GetType().Name)
        End Try
    End Sub

    Private Sub ThrowIfAutoDeleteCancelled(ct As CancellationToken)
        If ct.IsCancellationRequested Then
            Throw New OperationCanceledException(ct)
        End If
    End Sub

    Private Sub LogAutoDeleteRejectDiagnostic(message As String)
        If _apAutoDeleteDiagnosticRejectLogCount >= AP_AutoDeleteDiagnosticRejectLogLimit Then Return
        _apAutoDeleteDiagnosticRejectLogCount += 1
        ApDashboardLog($"🗑 Auto-delete diagnostic: {message}", "step")
    End Sub

    Private Sub LogAutoDeleteErrorDiagnostic(message As String)
        If _apAutoDeleteDiagnosticErrorLogCount >= AP_AutoDeleteDiagnosticErrorLogLimit Then Return
        _apAutoDeleteDiagnosticErrorLogCount += 1
        ApDashboardLog($"🗑 Auto-delete error diagnostic: {message}", "warn")
    End Sub

    Private Function GetAutoDeleteMailDiagnosticLabel(mi As MailItem, folderPath As String) As String
        Dim subjectText As String = ""
        Dim messageClassText As String = ""

        If mi IsNot Nothing Then
            Try
                subjectText = If(mi.Subject, "")
            Catch
            End Try

            Try
                messageClassText = If(mi.MessageClass, "")
            Catch
            End Try
        End If

        subjectText = subjectText.Replace(vbCr, " ").Replace(vbLf, " ").Trim()

        Return $"Folder='{folderPath}', Subject='{subjectText}', MessageClass='{messageClassText}'"
    End Function

    Private Sub PumpAutoDeleteUi(ByRef stats As AutoDeleteCleanupStats,
                                 ct As CancellationToken,
                                 currentScope As String,
                                 Optional force As Boolean = False)

        ThrowIfAutoDeleteCancelled(ct)

        Dim shouldLog As Boolean = force

        If Not shouldLog Then
            If stats.ScannedCount > 0 AndAlso
               stats.ScannedCount - stats.LastProgressLogScannedCount >= AP_AutoDeleteProgressItemInterval Then
                shouldLog = True
            ElseIf stats.FolderCount > 0 AndAlso
                   stats.FolderCount Mod AP_AutoDeleteProgressFolderInterval = 0 AndAlso
                   stats.FolderCount <> stats.LastProgressLogFolderCount Then
                shouldLog = True
            End If
        End If

        If shouldLog Then
            stats.LastProgressLogScannedCount = stats.ScannedCount
            stats.LastProgressLogFolderCount = stats.FolderCount

            Dim scopeLabel = If(String.IsNullOrWhiteSpace(currentScope), "(unknown folder)", currentScope)

            ApDashboardLog(
                $"🗑 Auto-delete progress: {stats.DeletedCount} item(s) removed, {stats.ErrorCount} error(s), {stats.ScannedCount} item(s) scanned across {stats.FolderCount} folder(s). Current: {scopeLabel}",
                "step")
        End If

        If force OrElse
           (stats.ScannedCount > 0 AndAlso stats.ScannedCount Mod AP_AutoDeleteUiYieldItemInterval = 0) OrElse
           (stats.FolderCount > 0 AndAlso stats.FolderCount Mod AP_AutoDeleteUiYieldFolderInterval = 0) Then
            Try
                System.Windows.Forms.Application.DoEvents()
            Catch
            End Try

            ThrowIfAutoDeleteCancelled(ct)
        End If
    End Sub

    Private Function GetAutoDeleteCutoffUtc() As DateTime?
        If _apConfig Is Nothing OrElse _apConfig.AutoDeleteAfterHours <= 0 Then Return Nothing
        Return DateTime.UtcNow.AddHours(_apConfig.AutoDeleteAfterHours)
    End Function

    ' Only real account delivery stores are eligible. Never enumerate every store in
    ' the profile: public folders, archive PSTs and stale mounted providers are unrelated.
    Private Function TryGetAutoDeleteTargetStoreIds(session As Microsoft.Office.Interop.Outlook.NameSpace,
                                                    ByRef storeIds As System.Collections.Generic.HashSet(Of System.String)) As System.Boolean
        storeIds = New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
        If session Is Nothing OrElse _apConfig Is Nothing Then Return False
        Dim monitored As System.String = If(_apConfig.MonitoredMailbox, System.String.Empty).Trim()
        Dim accounts As Microsoft.Office.Interop.Outlook.Accounts = Nothing
        Try
            accounts = session.Accounts
            For index As System.Int32 = 1 To accounts.Count
                Dim account As Microsoft.Office.Interop.Outlook.Account = Nothing
                Dim deliveryStore As Microsoft.Office.Interop.Outlook.Store = Nothing
                Try
                    account = accounts.Item(index)
                    If account Is Nothing Then Continue For
                    If monitored <> System.String.Empty AndAlso
                       Not System.String.Equals(account.SmtpAddress, monitored, System.StringComparison.OrdinalIgnoreCase) Then Continue For
                    deliveryStore = account.DeliveryStore
                    If Not IsAutoDeleteStoreAlreadyOpen(deliveryStore, "account delivery store") Then Continue For
                    If deliveryStore.ExchangeStoreType = Microsoft.Office.Interop.Outlook.OlExchangeStoreType.olExchangePublicFolder Then Continue For
                    Dim storeId As System.String = deliveryStore.StoreID
                    If Not System.String.IsNullOrWhiteSpace(storeId) Then storeIds.Add(storeId)
                Catch ex As System.Exception
                    System.Diagnostics.Debug.WriteLine("Auto-delete account scope unavailable; skipped without opening a store: " & ex.Message)
                Finally
                    If deliveryStore IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(deliveryStore)
                    If account IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(account)
                End Try
            Next
        Finally
            If accounts IsNot Nothing Then System.Runtime.InteropServices.Marshal.ReleaseComObject(accounts)
        End Try
        Return storeIds.Count > 0
    End Function

    ' Never activate an unopened provider from unattended maintenance. Outlook can display
    ' a native data-file dialog before a GetRootFolder/GetDefaultFolder call throws.
    ' Do not read DisplayName/StoreID/FilePath for diagnostics before this gate.
    Private Function IsAutoDeleteStoreAlreadyOpen(store As Microsoft.Office.Interop.Outlook.Store,
                                                   context As System.String) As System.Boolean
        If store Is Nothing Then Return False
        Try
            If store.IsOpen Then Return True
            System.Diagnostics.Debug.WriteLine(context & ": store is not open; unattended maintenance skipped without opening it.")
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine(context & ": store open state unavailable; unattended maintenance skipped: " & ex.Message)
        End Try
        Return False
    End Function

    Private Function ShouldProcessAutoDeleteStore(store As Microsoft.Office.Interop.Outlook.Store,
                                                  targetStoreId As System.String,
                                                  context As System.String) As System.Boolean
        If Not IsAutoDeleteStoreAlreadyOpen(store, context) Then Return False
        If System.String.IsNullOrWhiteSpace(targetStoreId) Then Return False

        Try
            If store.ExchangeStoreType = Microsoft.Office.Interop.Outlook.OlExchangeStoreType.olExchangePublicFolder Then Return False
            Return store.StoreID.Equals(targetStoreId, System.StringComparison.OrdinalIgnoreCase)
        Catch ex As System.Exception
            LogAutoDeleteErrorDiagnostic(context & ": store identity unavailable; maintenance deferred: " & ex.Message)
            Return False
        End Try
    End Function

    Private Function GetCleanupGroupId(mi As MailItem) As String
        If mi Is Nothing Then Return Nothing

        Dim value As System.String = Nothing
        If TryGetNamedStringProperty(mi, AP_CleanupGroupIdProperty, value) AndAlso Not System.String.IsNullOrWhiteSpace(value) Then Return value.Trim()
        Return Nothing
    End Function

    Friend Function GetOrCreateCleanupGroupId(mi As MailItem) As String
        If mi Is Nothing Then Return Nothing
        If _apConfig Is Nothing OrElse _apConfig.AutoDeleteAfterHours <= 0 Then Return Nothing

        Dim existing = GetCleanupGroupId(mi)
        If Not String.IsNullOrWhiteSpace(existing) Then Return existing

        Dim groupId = Guid.NewGuid().ToString("N")

        Try
            mi.PropertyAccessor.SetProperty(AP_CleanupGroupIdProperty, groupId)
            mi.Save()
        Catch ex As System.Exception
            Debug.WriteLine($"[AutoPilot] Failed to create cleanup group ID: {ex.Message}")
        End Try

        Return groupId
    End Function

    Friend Sub StampCleanupMetadata(mi As MailItem,
                                    groupId As String,
                                    isEligible As Boolean,
                                    answeredUtc As DateTime?,
                                    deleteAfterUtc As DateTime?,
                                    Optional saveItem As Boolean = True)

        If mi Is Nothing OrElse String.IsNullOrWhiteSpace(groupId) Then Return

        ' A provider failure for one field must not suppress the remaining independent fields.
        SetAutoDeleteProperty(mi, AP_CleanupGroupIdProperty, groupId)
        SetAutoDeleteProperty(mi, AP_CleanupEligibleProperty, If(isEligible, "true", "false"))
        SetAutoDeleteProperty(mi, AP_CleanupAnsweredUtcProperty, If(answeredUtc.HasValue, answeredUtc.Value.ToString("o", CultureInfo.InvariantCulture), ""))
        SetAutoDeleteProperty(mi, AP_CleanupDeleteAfterUtcProperty, If(deleteAfterUtc.HasValue, deleteAfterUtc.Value.ToString("o", CultureInfo.InvariantCulture), ""))
        If saveItem Then
            Try
                mi.Save()
            Catch ex As System.Exception
                LogAutoDeleteErrorDiagnostic("Cleanup metadata could not be saved: " & ex.Message)
            End Try
        End If
    End Sub


    ''' <summary>
    ''' Schedules an auto-reply/out-of-office mail for auto-deletion by stamping it with
    ''' the cleanup group ID of its originating AutoPilot conversation. Such mails are not
    ''' processed, but should still be removed by the retention timer alongside the group.
    ''' </summary>
    Friend Sub TagAutoReplyOrOofForCleanup(oofMail As MailItem)
        If oofMail Is Nothing Then Return
        If _apConfig Is Nothing OrElse _apConfig.AutoDeleteAfterHours <= 0 Then Return

        Dim groupId = TryGetCleanupGroupIdFromConversation(oofMail)
        If String.IsNullOrWhiteSpace(groupId) Then Return

        Dim deleteAfterUtc = GetAutoDeleteCutoffUtc()
        If Not deleteAfterUtc.HasValue Then Return

        StampCleanupMetadata(
            oofMail,
            groupId,
            isEligible:=True,
            answeredUtc:=DateTime.UtcNow,
            deleteAfterUtc:=deleteAfterUtc,
            saveItem:=True)

        ApDashboardLog(
            $"🗑 Auto-delete scheduled for auto-reply/OOF in group {groupId} in {_apConfig.AutoDeleteAfterHours}h.",
            "step")
    End Sub

    ''' <summary>
    ''' Finds an existing cleanup group ID for a mail by inspecting the item itself and then
    ''' walking its conversation thread for a sibling that already carries a group ID.
    ''' </summary>
    Private Function TryGetCleanupGroupIdFromConversation(mi As MailItem) As String
        If mi Is Nothing Then Return Nothing

        ' 1. The item itself may already carry a group id.
        Dim ownGroupId = GetCleanupGroupId(mi)
        If Not String.IsNullOrWhiteSpace(ownGroupId) Then Return ownGroupId

        ' 2. Walk the conversation thread to find a sibling with a cleanup group id.
        Dim conversation As Conversation = Nothing
        Try
            conversation = mi.GetConversation()
        Catch
            ' GetConversation can fail on some store types
        End Try

        If conversation IsNot Nothing Then
            Try
                Dim rootItems As SimpleItems = conversation.GetRootItems()
                If rootItems IsNot Nothing Then
                    For Each rootItem As Object In rootItems
                        Dim found = FindCleanupGroupIdInConversationNode(conversation, rootItem, 0)
                        If Not String.IsNullOrWhiteSpace(found) Then Return found
                    Next
                End If
            Catch
                ' Conversation API can throw on certain store types
            End Try
        End If

        Return Nothing
    End Function

    ''' <summary>Recursively searches conversation tree nodes for an existing cleanup group ID.</summary>
    Private Function FindCleanupGroupIdInConversationNode(conv As Conversation,
                                                          item As Object,
                                                          depth As Integer) As String
        If depth > AP_MaxThreadDepth Then Return Nothing

        Try
            Dim nodeMail = TryCast(item, MailItem)
            If nodeMail IsNot Nothing Then
                Dim gid = GetCleanupGroupId(nodeMail)
                If Not String.IsNullOrWhiteSpace(gid) Then Return gid
            End If

            Dim children As SimpleItems = conv.GetChildren(item)
            If children IsNot Nothing Then
                For Each child As Object In children
                    Dim found = FindCleanupGroupIdInConversationNode(conv, child, depth + 1)
                    If Not String.IsNullOrWhiteSpace(found) Then Return found
                Next
            End If
        Catch
            ' Ignore individual node errors
        End Try

        Return Nothing
    End Function

    Friend Sub MarkMailGroupAsAnsweredAndEligible(originalMail As MailItem, Optional answeredUtcOverride As System.DateTime? = Nothing)
        If originalMail Is Nothing Then Return

        Dim deleteAfterUtc = GetAutoDeleteCutoffUtc()
        If Not deleteAfterUtc.HasValue Then Return

        Dim groupId = GetOrCreateCleanupGroupId(originalMail)
        If String.IsNullOrWhiteSpace(groupId) Then Return

        Dim answeredUtc = If(answeredUtcOverride, System.DateTime.UtcNow).ToUniversalTime()
        If answeredUtcOverride.HasValue Then deleteAfterUtc = answeredUtc.AddHours(_apConfig.AutoDeleteAfterHours)

        StampCleanupMetadata(
            originalMail,
            groupId,
            isEligible:=True,
            answeredUtc:=answeredUtc,
            deleteAfterUtc:=deleteAfterUtc,
            saveItem:=True)

        Dim stampedCount As Integer = 0
        ApplyEligibilityToGroupInAllStores(groupId, answeredUtc, deleteAfterUtc.Value, stampedCount)

        ApDashboardLog(
            $"🗑 Auto-delete scheduled for group {groupId} in {_apConfig.AutoDeleteAfterHours}h ({stampedCount} item(s) marked).",
            "step")
    End Sub

    Friend Sub MarkMailGroupRepliesAsAnsweredAndEligible(originalMail As MailItem)
        If originalMail Is Nothing Then Return

        Dim deleteAfterUtc = GetAutoDeleteCutoffUtc()
        If Not deleteAfterUtc.HasValue Then Return

        Dim groupId = GetOrCreateCleanupGroupId(originalMail)
        If String.IsNullOrWhiteSpace(groupId) Then Return

        Dim answeredUtc = DateTime.UtcNow
        Dim stampedCount As Integer = 0

        ApplyEligibilityToGroupInAllStores(groupId, answeredUtc, deleteAfterUtc.Value, stampedCount)

        ApDashboardLog(
            $"🗑 Auto-delete scheduled for sent replies in group {groupId} in {_apConfig.AutoDeleteAfterHours}h ({stampedCount} item(s) marked).",
            "step")
    End Sub

    Private Sub ApplyEligibilityToGroupInAllStores(groupId As String,
                                                   answeredUtc As DateTime,
                                                   deleteAfterUtc As DateTime,
                                                   ByRef stampedCount As Integer)

        Dim session As Microsoft.Office.Interop.Outlook.NameSpace = Nothing

        Dim elapsed = System.Diagnostics.Stopwatch.StartNew()
        ApDashboardLog("Checking existing AutoPilot mail for retention eligibility.", "step")
        Try
            session = Application.GetNamespace("MAPI")

            Dim targetStoreIds As System.Collections.Generic.HashSet(Of System.String) = Nothing
            If Not TryGetAutoDeleteTargetStoreIds(session, targetStoreIds) Then Return

            For Each targetStoreId As System.String In targetStoreIds
                Dim store As Store = Nothing
                Dim rootFolder As MAPIFolder = Nothing

                Try
                    store = session.GetStoreFromID(targetStoreId)
                    If Not ShouldProcessAutoDeleteStore(store, targetStoreId, "account delivery store") Then Continue For

                    Try
                        rootFolder = store.GetRootFolder()
                        ApplyEligibilityToGroupInFolderTree(rootFolder, groupId, answeredUtc, deleteAfterUtc, stampedCount)
                    Catch
                    Finally
                        If rootFolder IsNot Nothing Then Try : Marshal.ReleaseComObject(rootFolder) : Catch : End Try
                        rootFolder = Nothing
                    End Try

                Catch
                Finally
                    If store IsNot Nothing Then Try : Marshal.ReleaseComObject(store) : Catch : End Try
                End Try
            Next
        Catch ex As System.Exception
            Debug.WriteLine($"[AutoPilot] ApplyEligibilityToGroupInAllStores error: {ex.Message}")
        Finally
            If session IsNot Nothing Then Try : Marshal.ReleaseComObject(session) : Catch : End Try
            ApDashboardLog($"Retention eligibility check finished after {elapsed.ElapsedMilliseconds} ms ({stampedCount} marked).", "step")
        End Try
    End Sub


    ''' <summary>
    ''' Robustly identifies the Outbox/Drafts using the store's own default-folder objects and a
    ''' name fallback, avoiding the fragile long-vs-short-term EntryID comparison. This is the
    ''' authoritative gate used to keep the cleanup sweeps out of transmission folders.
    ''' </summary>
    Private Function IsTransmissionFolderByType(folder As MAPIFolder) As Boolean
        If folder Is Nothing Then Return False

        Dim store As Store = Nothing
        Try
            Try : store = folder.Store : Catch : End Try

            If store IsNot Nothing Then
                For Each special In {OlDefaultFolders.olFolderOutbox, OlDefaultFolders.olFolderDrafts}
                    Dim specialFolder As MAPIFolder = Nothing
                    Try
                        specialFolder = store.GetDefaultFolder(special)
                        If specialFolder IsNot Nothing Then
                            ' Use identity when available. An ordinary subfolder can share the default folder's name.
                            Dim candidateId As System.String = Nothing
                            Dim specialId As System.String = Nothing
                            Try
                                candidateId = folder.EntryID
                                specialId = specialFolder.EntryID
                            Catch ex As System.Exception
                            End Try
                            If Not System.String.IsNullOrEmpty(candidateId) AndAlso Not System.String.IsNullOrEmpty(specialId) Then
                                If System.String.Equals(candidateId, specialId, System.StringComparison.OrdinalIgnoreCase) Then Return True
                            ElseIf System.String.Equals(specialFolder.Name, folder.Name, System.StringComparison.OrdinalIgnoreCase) Then
                                Return True
                            End If
                        End If
                    Catch
                    Finally
                        If specialFolder IsNot Nothing Then Try : Marshal.ReleaseComObject(specialFolder) : Catch : End Try
                    End Try
                Next
            End If
        Catch
        Finally
            If store IsNot Nothing Then Try : Marshal.ReleaseComObject(store) : Catch : End Try
        End Try

        Return False
    End Function

    ''' <summary>
    ''' Returns True if the folder is the Outbox or Drafts of its store. These folders hold
    ''' items in a pending/transmittable state whose submit flag must not be disturbed by a
    ''' .Save() from the cleanup sweep, so they are always excluded from auto-delete scanning.
    ''' </summary>
    Private Function IsTransmissionFolder(folder As MAPIFolder) As Boolean
        If folder Is Nothing Then Return False

        Dim store As Store = Nothing
        Try
            store = folder.Store
            If store Is Nothing Then Return False

            Dim folderId As String = Nothing
            Try : folderId = folder.EntryID : Catch : End Try
            If String.IsNullOrEmpty(folderId) Then Return False

            For Each special In {OlDefaultFolders.olFolderOutbox, OlDefaultFolders.olFolderDrafts}
                Dim specialFolder As MAPIFolder = Nothing
                Try
                    specialFolder = store.GetDefaultFolder(special)
                    If specialFolder IsNot Nothing AndAlso
                       String.Equals(specialFolder.EntryID, folderId, StringComparison.OrdinalIgnoreCase) Then
                        Return True
                    End If
                Catch
                    ' Not every store exposes every special folder (e.g. some IMAP/PST stores).
                Finally
                    If specialFolder IsNot Nothing Then Try : Marshal.ReleaseComObject(specialFolder) : Catch : End Try
                End Try
            Next
        Catch
            Return False
        Finally
            If store IsNot Nothing Then Try : Marshal.ReleaseComObject(store) : Catch : End Try
        End Try

        Return False
    End Function

    Private Function IsAutoDeleteMailFolder(folder As MAPIFolder) As Boolean
        If folder Is Nothing Then Return False

        Try
            If folder.DefaultItemType <> OlItemType.olMailItem Then Return False
        Catch
            Return False
        End Try

        ' NEVER scan transmission folders (Outbox / Drafts). A reply is stamped with its cleanup
        ' group ID before .Send() and is briefly present in the Outbox with its submit flag set.
        ' If the eligibility sweep touches it there and calls StampCleanupMetadata(saveItem:=True),
        ' the resulting mi.Save() clears PR_SUBMIT_FLAGS — demoting the item to a non-italic saved
        ' message that Send/Receive ignores, leaving it stuck in the Outbox until manually opened
        ' and re-sent. Excluding these folders prevents that regression and also avoids ever
        ' deleting a pending outbound item.
        If IsTransmissionFolderByType(folder) Then Return False

        ' A folder that defaults to mail items can still report a blank or non-"IPM.Note"
        ' DefaultMessageClass. This is common for Deleted Items and for some Sent Items /
        ' IMAP folders. Rejecting those folders here previously caused the entire Deleted
        ' Items folder (the "Bin") to be skipped, so expired AutoPilot items were never
        ' propagated as eligible nor deleted. Each candidate item is still validated via
        ' TryCast to MailItem and by its cleanup metadata before deletion, so scanning
        ' these folders is safe. Only reject folders whose DefaultMessageClass clearly
        ' identifies a non-mail folder (appointments, contacts, tasks, notes, journals).
        Try
            Dim defaultMessageClass = If(folder.DefaultMessageClass, "")
            If String.IsNullOrWhiteSpace(defaultMessageClass) Then Return True
            If defaultMessageClass.StartsWith("IPM.Note", StringComparison.OrdinalIgnoreCase) Then Return True
            If defaultMessageClass.StartsWith("IPM.Post", StringComparison.OrdinalIgnoreCase) Then Return True

            Return False
        Catch
            Return True
        End Try
    End Function

    Private Sub ApplyEligibilityToGroupInFolderTree(folder As MAPIFolder,
                                                    groupId As String,
                                                    answeredUtc As DateTime,
                                                    deleteAfterUtc As DateTime,
                                                    ByRef stampedCount As Integer)

        If folder Is Nothing Then Return

        If IsTransmissionFolderByType(folder) Then
            Return
        End If

        Dim items As Items = Nothing
        Dim subFolders As Folders = Nothing

        Try
            If IsAutoDeleteMailFolder(folder) Then
                items = folder.Items

                For i As Integer = items.Count To 1 Step -1
                    Dim obj As Object = Nothing
                    Dim mi As MailItem = Nothing

                    Try
                        obj = items(i)
                        mi = TryCast(obj, MailItem)
                        If mi Is Nothing Then Continue For

                        If Not String.Equals(GetCleanupGroupId(mi), groupId, StringComparison.OrdinalIgnoreCase) Then Continue For

                        StampCleanupMetadata(
                            mi,
                            groupId,
                            isEligible:=True,
                            answeredUtc:=answeredUtc,
                            deleteAfterUtc:=deleteAfterUtc,
                            saveItem:=True)

                        stampedCount += 1
                    Catch
                    Finally
                        If mi IsNot Nothing Then Try : Marshal.ReleaseComObject(mi) : Catch : End Try
                        If obj IsNot Nothing AndAlso Not ReferenceEquals(obj, mi) Then
                            Try : Marshal.ReleaseComObject(obj) : Catch : End Try
                        End If
                    End Try
                Next
            End If

            subFolders = folder.Folders
            For i As Integer = 1 To subFolders.Count
                Dim child As MAPIFolder = Nothing
                Try
                    child = subFolders(i)
                    ApplyEligibilityToGroupInFolderTree(child, groupId, answeredUtc, deleteAfterUtc, stampedCount)
                Catch
                Finally
                    If child IsNot Nothing Then Try : Marshal.ReleaseComObject(child) : Catch : End Try
                End Try
            Next
        Catch
        Finally
            If subFolders IsNot Nothing Then Try : Marshal.ReleaseComObject(subFolders) : Catch : End Try
            If items IsNot Nothing Then Try : Marshal.ReleaseComObject(items) : Catch : End Try
        End Try
    End Sub

    Private Function DeleteExpiredAutoPilotItemsOutsideDeletedItems(ct As CancellationToken,
                                                                    nowUtc As DateTime) As AutoDeleteCleanupStats
        Dim stats As New AutoDeleteCleanupStats()
        Dim session As Microsoft.Office.Interop.Outlook.NameSpace = Nothing

        Try
            session = Application.GetNamespace("MAPI")

            Dim targetStoreIds As System.Collections.Generic.HashSet(Of System.String) = Nothing
            If Not TryGetAutoDeleteTargetStoreIds(session, targetStoreIds) Then
                stats.ErrorCount += 1
                LogAutoDeleteErrorDiagnostic("No open account delivery store matched the monitored scope; cleanup scope was not broadened.")
                Return stats
            End If

            For Each targetStoreId As System.String In targetStoreIds
                ThrowIfAutoDeleteCancelled(ct)

                Dim store As Store = Nothing
                Dim root As MAPIFolder = Nothing
                Dim deletedItems As MAPIFolder = Nothing
                Dim storeLabel As String = "account delivery store"

                Try
                    store = session.GetStoreFromID(targetStoreId)
                    If Not ShouldProcessAutoDeleteStore(store, targetStoreId, "account delivery store") Then Continue For

                    Try
                        storeLabel = If(store.DisplayName, storeLabel)
                    Catch
                    End Try

                    root = store.GetRootFolder()
                    Try
                        deletedItems = store.GetDefaultFolder(OlDefaultFolders.olFolderDeletedItems)
                    Catch
                        deletedItems = Nothing
                    End Try

                    ApDashboardLog($"🗑 Auto-delete scanning mailbox folders in {storeLabel}...", "step")

                    DeleteExpiredItemsOutsideDeletedItemsTree(
                        root,
                        If(deletedItems IsNot Nothing, deletedItems.EntryID, ""),
                        nowUtc,
                        stats,
                        ct)
                Catch ex As OperationCanceledException
                    Throw
                Catch ex As System.Exception
                    stats.ErrorCount += 1
                    LogAutoDeleteErrorDiagnostic("Store '" & storeLabel & "': " & ex.Message)
                Finally
                    If deletedItems IsNot Nothing Then Try : Marshal.ReleaseComObject(deletedItems) : Catch : End Try
                    If root IsNot Nothing Then Try : Marshal.ReleaseComObject(root) : Catch : End Try
                    If store IsNot Nothing Then Try : Marshal.ReleaseComObject(store) : Catch : End Try
                End Try
            Next
        Catch ex As OperationCanceledException
            Throw
        Catch ex As System.Exception
            Debug.WriteLine($"[AutoPilot] DeleteExpiredAutoPilotItemsOutsideDeletedItems error: {ex.Message}")
        Finally
            If session IsNot Nothing Then Try : Marshal.ReleaseComObject(session) : Catch : End Try
        End Try

        Return stats
    End Function

    Private Function DeleteExpiredAutoPilotItemsInsideDeletedItems(ct As CancellationToken,
                                                                   nowUtc As DateTime) As AutoDeleteCleanupStats
        Dim stats As New AutoDeleteCleanupStats()
        Dim session As Microsoft.Office.Interop.Outlook.NameSpace = Nothing

        Try
            session = Application.GetNamespace("MAPI")

            Dim targetStoreIds As System.Collections.Generic.HashSet(Of System.String) = Nothing
            If Not TryGetAutoDeleteTargetStoreIds(session, targetStoreIds) Then
                stats.ErrorCount += 1
                LogAutoDeleteErrorDiagnostic("No open account delivery store matched the monitored scope; cleanup scope was not broadened.")
                Return stats
            End If

            For Each targetStoreId As System.String In targetStoreIds
                ThrowIfAutoDeleteCancelled(ct)

                Dim store As Store = Nothing
                Dim deletedItems As MAPIFolder = Nothing
                Dim storeLabel As String = "account delivery store"

                Try
                    store = session.GetStoreFromID(targetStoreId)
                    If Not ShouldProcessAutoDeleteStore(store, targetStoreId, "account delivery store") Then Continue For

                    Try
                        storeLabel = If(store.DisplayName, storeLabel)
                    Catch
                    End Try

                    deletedItems = store.GetDefaultFolder(OlDefaultFolders.olFolderDeletedItems)
                    ApDashboardLog($"🗑 Auto-delete scanning Deleted Items in {storeLabel}...", "step")
                    DeleteExpiredItemsInFolderTree(deletedItems, nowUtc, stats, ct)
                Catch ex As OperationCanceledException
                    Throw
                Catch ex As System.Exception
                    stats.ErrorCount += 1
                    LogAutoDeleteErrorDiagnostic("Store '" & storeLabel & "': " & ex.Message)
                Finally
                    If deletedItems IsNot Nothing Then Try : Marshal.ReleaseComObject(deletedItems) : Catch : End Try
                    If store IsNot Nothing Then Try : Marshal.ReleaseComObject(store) : Catch : End Try
                End Try
            Next
        Catch ex As OperationCanceledException
            Throw
        Catch ex As System.Exception
            Debug.WriteLine($"[AutoPilot] DeleteExpiredAutoPilotItemsInsideDeletedItems error: {ex.Message}")
        Finally
            If session IsNot Nothing Then Try : Marshal.ReleaseComObject(session) : Catch : End Try
        End Try

        Return stats
    End Function

    Private Sub DeleteExpiredItemsOutsideDeletedItemsTree(folder As MAPIFolder,
                                                          deletedItemsEntryId As String,
                                                          nowUtc As DateTime,
                                                          ByRef stats As AutoDeleteCleanupStats,
                                                          ct As CancellationToken)

        If folder Is Nothing Then Return
        If IsTransmissionFolderByType(folder) Then Return

        ThrowIfAutoDeleteCancelled(ct)

        Dim folderPath As String = "(unknown folder)"
        Try
            folderPath = folder.FolderPath
        Catch
        End Try

        stats.FolderCount += 1
        PumpAutoDeleteUi(stats, ct, folderPath)

        Try
            If Not String.IsNullOrWhiteSpace(deletedItemsEntryId) AndAlso
               folder.EntryID.Equals(deletedItemsEntryId, StringComparison.OrdinalIgnoreCase) Then
                Return
            End If
        Catch
        End Try

        DeleteExpiredItemsInCurrentFolder(folder, nowUtc, stats, ct)

        Dim subFolders As Folders = Nothing
        Try
            subFolders = folder.Folders
            For i As Integer = 1 To subFolders.Count
                Dim child As MAPIFolder = Nothing
                Try
                    child = subFolders(i)
                    DeleteExpiredItemsOutsideDeletedItemsTree(child, deletedItemsEntryId, nowUtc, stats, ct)
                Catch ex As OperationCanceledException
                    Throw
                Catch
                Finally
                    If child IsNot Nothing Then Try : Marshal.ReleaseComObject(child) : Catch : End Try
                End Try
            Next
        Catch ex As OperationCanceledException
            Throw
        Catch
        Finally
            If subFolders IsNot Nothing Then Try : Marshal.ReleaseComObject(subFolders) : Catch : End Try
        End Try
    End Sub

    Private Sub DeleteExpiredItemsInFolderTree(folder As MAPIFolder,
                                               nowUtc As DateTime,
                                               ByRef stats As AutoDeleteCleanupStats,
                                               ct As CancellationToken)

        If folder Is Nothing Then Return
        If IsTransmissionFolderByType(folder) Then Return

        ThrowIfAutoDeleteCancelled(ct)

        Dim folderPath As String = "(unknown folder)"
        Try
            folderPath = folder.FolderPath
        Catch
        End Try

        stats.FolderCount += 1
        PumpAutoDeleteUi(stats, ct, folderPath)

        DeleteExpiredItemsInCurrentFolder(folder, nowUtc, stats, ct)

        Dim subFolders As Folders = Nothing
        Try
            subFolders = folder.Folders
            For i As Integer = 1 To subFolders.Count
                Dim child As MAPIFolder = Nothing
                Try
                    child = subFolders(i)
                    DeleteExpiredItemsInFolderTree(child, nowUtc, stats, ct)
                Catch ex As OperationCanceledException
                    Throw
                Catch
                Finally
                    If child IsNot Nothing Then Try : Marshal.ReleaseComObject(child) : Catch : End Try
                End Try
            Next
        Catch ex As OperationCanceledException
            Throw
        Catch
        Finally
            If subFolders IsNot Nothing Then Try : Marshal.ReleaseComObject(subFolders) : Catch : End Try
        End Try
    End Sub

    Private Sub DeleteExpiredItemsInCurrentFolder(folder As MAPIFolder,
                                                  nowUtc As DateTime,
                                                  ByRef stats As AutoDeleteCleanupStats,
                                                  ct As CancellationToken)

        Dim items As Items = Nothing
        Dim folderPath As String = "(unknown folder)"
        Dim processedInFolder As Integer = 0

        Try
            Try
                folderPath = folder.FolderPath
            Catch
            End Try

            If Not IsAutoDeleteMailFolder(folder) Then Return

            items = folder.Items

            For i As Integer = items.Count To 1 Step -1
                Dim obj As Object = Nothing
                Dim mi As MailItem = Nothing

                Try
                    processedInFolder += 1
                    If processedInFolder Mod AP_AutoDeleteUiYieldItemInterval = 0 Then
                        PumpAutoDeleteUi(stats, ct, folderPath)
                    End If

                    obj = items(i)
                    mi = TryCast(obj, MailItem)
                    If mi Is Nothing Then Continue For

                    stats.Examined += 1
                    If Not ShouldAutoDeleteMail(mi, nowUtc, stats) Then Continue For

                    stats.ScannedCount += 1
                    PumpAutoDeleteUi(stats, ct, folderPath)

                    mi.Delete()
                    stats.DeletedCount += 1
                Catch ex As OperationCanceledException
                    Throw
                Catch ex As System.Exception
                    stats.ErrorCount += 1
                    LogAutoDeleteErrorDiagnostic($"Folder='{folderPath}', ItemIndex={i}: {ex.Message}")
                Finally
                    If mi IsNot Nothing Then Try : Marshal.ReleaseComObject(mi) : Catch : End Try
                    If obj IsNot Nothing AndAlso Not ReferenceEquals(obj, mi) Then
                        Try : Marshal.ReleaseComObject(obj) : Catch : End Try
                    End If
                End Try
            Next
        Catch ex As OperationCanceledException
            Throw
        Catch ex As System.Exception
            stats.ErrorCount += 1
            ApDashboardLog($"🗑 Auto-delete folder scan error: {folderPath} — {ex.Message}", "warn")
        Finally
            If items IsNot Nothing Then Try : Marshal.ReleaseComObject(items) : Catch : End Try
        End Try
    End Sub

    Private Function BuildAutoDeleteRestriction(nowUtc As DateTime) As String
        Dim eligibleProperty = ChrW(34) & AP_CleanupEligibleProperty & ChrW(34)
        Dim deleteAfterProperty = ChrW(34) & AP_CleanupDeleteAfterUtcProperty & ChrW(34)
        Dim nowUtcText = nowUtc.ToString("o", CultureInfo.InvariantCulture).Replace("'", "''")

        Return "@SQL=" &
            eligibleProperty & " = 'true' AND " &
            deleteAfterProperty & " <= '" & nowUtcText & "'"
    End Function

    Private Function ShouldAutoDeleteMail(mi As MailItem,
                                          nowUtc As DateTime,
                                          ByRef stats As AutoDeleteCleanupStats) As Boolean
        If mi Is Nothing OrElse _apConfig Is Nothing OrElse _apConfig.AutoDeleteAfterHours <= 0 Then Return False
        Dim groupId = GetCleanupGroupId(mi)
        If IsAutoDeleteWorkProtected(mi, groupId) Then
            stats.ProtectedCount += 1
            Return False
        End If
        Dim eligibleRaw As System.String = Nothing
        Dim deleteAfterUtc As System.DateTime
        If Not System.String.IsNullOrWhiteSpace(groupId) AndAlso
           TryGetNamedStringProperty(mi, AP_CleanupEligibleProperty, eligibleRaw) AndAlso
           "true".Equals(eligibleRaw, System.StringComparison.OrdinalIgnoreCase) AndAlso
           TryGetNamedDateUtcProperty(mi, AP_CleanupDeleteAfterUtcProperty, deleteAfterUtc) Then
            Dim ownOutgoing As System.Boolean = False
            If Not HasLocalAutoDeleteMetadata(mi) AndAlso Not IsRecognizedAutoDeleteMail(mi, ownOutgoing) Then Return False
            If deleteAfterUtc > nowUtc Then stats.NotDue += 1
        Return deleteAfterUtc <= nowUtc
        End If

        ' Recover legacy items only from positive host ownership evidence, never subject/body/filter matches.
        Dim isOwnOutgoing As System.Boolean = False
        If Not IsRecognizedAutoDeleteMail(mi, isOwnOutgoing) Then
            stats.Unrecognized += 1
            Return False
        End If
        Dim basis As System.DateTime
        Dim basisName As System.String = "answered metadata"
        If Not TryGetNamedDateUtcProperty(mi, AP_CleanupAnsweredUtcProperty, basis) Then
            Try
                If isOwnOutgoing Then
                    basis = mi.SentOn.ToUniversalTime()
                    basisName = "original SentOn"
                Else
                    ' Conservative bound for an already-processed incoming item whose answer metadata is lost.
                    basis = mi.LastModificationTime.ToUniversalTime()
                    basisName = "processed item's last modification (answer time unavailable)"
                End If
            Catch ex As System.Exception
                LogAutoDeleteRejectDiagnostic("Recognized mail has no reliable retention basis: " & ex.Message)
                Return False
            End Try
        End If
        If basis = System.DateTime.MinValue OrElse basis = System.DateTime.MaxValue OrElse basis.Year >= 4500 OrElse basis > nowUtc.AddMinutes(5) Then Return False
        Try
            deleteAfterUtc = basis.AddHours(_apConfig.AutoDeleteAfterHours)
        Catch ex As System.ArgumentOutOfRangeException
            LogAutoDeleteRejectDiagnostic("Invalid retention duration/date: " & ex.Message)
            Return False
        End Try
        If System.String.IsNullOrWhiteSpace(groupId) Then groupId = System.Guid.NewGuid().ToString("N")
        StampCleanupMetadata(mi, groupId, True, basis, deleteAfterUtc, True)
        ' A repair must be verifiable before this pass may delete the item.
        Dim savedEligible As System.String = Nothing
        Dim savedCutoff As System.DateTime
        If Not TryGetNamedStringProperty(mi, AP_CleanupEligibleProperty, savedEligible) OrElse
           Not "true".Equals(savedEligible, System.StringComparison.OrdinalIgnoreCase) OrElse
           Not TryGetNamedDateUtcProperty(mi, AP_CleanupDeleteAfterUtcProperty, savedCutoff) OrElse savedCutoff <> deleteAfterUtc Then Return False
        LogAutoDeleteRejectDiagnostic("Recovered AutoPilot retention from " & basisName & "; expiry=" & deleteAfterUtc.ToString("o", System.Globalization.CultureInfo.InvariantCulture))
        If deleteAfterUtc > nowUtc Then stats.NotDue += 1
        Return deleteAfterUtc <= nowUtc
    End Function

    Private Function HasLocalAutoDeleteMetadata(mi As Microsoft.Office.Interop.Outlook.MailItem) As System.Boolean
        Try
            For Each propertyName In New System.String() {AP_CleanupGroupIdProperty, AP_CleanupEligibleProperty, AP_CleanupDeleteAfterUtcProperty}
                If System.String.IsNullOrWhiteSpace(System.Convert.ToString(mi.PropertyAccessor.GetProperty(propertyName), System.Globalization.CultureInfo.InvariantCulture)) Then Return False
            Next
            Return True
        Catch ex As System.Exception
            Return False
        End Try
    End Function

    Private Sub SetAutoDeleteProperty(mi As Microsoft.Office.Interop.Outlook.MailItem, propertyName As System.String, value As System.String)
        Try
            mi.PropertyAccessor.SetProperty(propertyName, value)
        Catch ex As System.Exception
            LogAutoDeleteErrorDiagnostic("Cannot stamp " & propertyName & ": " & ex.Message)
        End Try
    End Sub

    Private Sub CaptureAutoDeleteWorkProtection()
        _apAutoDeleteProtectedGroups.Clear()
        _apAutoDeleteSendingAddresses.Clear()
        Dim session As Microsoft.Office.Interop.Outlook.NameSpace = Nothing
        Dim accounts As Microsoft.Office.Interop.Outlook.Accounts = Nothing
        Try
            session = Application.GetNamespace("MAPI")
            accounts = session.Accounts
            For index As System.Int32 = 1 To accounts.Count
                Dim account As Microsoft.Office.Interop.Outlook.Account = Nothing
                Try
                    account = accounts.Item(index)
                    Dim address As System.String = account?.SmtpAddress
                    If Not System.String.IsNullOrWhiteSpace(address) Then _apAutoDeleteSendingAddresses.Add(address.Trim())
                Catch ex As System.Exception
                    LogAutoDeleteErrorDiagnostic("Cannot read sending account address: " & ex.Message)
                Finally
                    If account IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(account) Then System.Runtime.InteropServices.Marshal.ReleaseComObject(account)
                End Try
            Next
            Dim activeIds = _apQueuedOrProcessingEntryIds.Keys.Concat(_apPendingApprovals.Keys).ToList()
            If Not System.String.IsNullOrWhiteSpace(_apCurrentProcessingEntryId) Then activeIds.Add(_apCurrentProcessingEntryId)
            For Each entryId In activeIds.Distinct(System.StringComparer.OrdinalIgnoreCase)
                Dim item As System.Object = Nothing
                Try
                    item = session.GetItemFromID(entryId)
                    Dim mail = TryCast(item, Microsoft.Office.Interop.Outlook.MailItem)
                    Dim groupId = GetCleanupGroupId(mail)
                    If Not System.String.IsNullOrWhiteSpace(groupId) Then _apAutoDeleteProtectedGroups.Add(groupId)
                Catch ex As System.Exception
                    ' The entry itself is still protected by its queue/pending identifier.
                Finally
                    If item IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(item) Then System.Runtime.InteropServices.Marshal.ReleaseComObject(item)
                End Try
            Next
        Finally
            If accounts IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(accounts) Then System.Runtime.InteropServices.Marshal.ReleaseComObject(accounts)
            If session IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(session) Then System.Runtime.InteropServices.Marshal.ReleaseComObject(session)
        End Try
    End Sub

    Private Function IsAutoDeleteWorkProtected(mi As Microsoft.Office.Interop.Outlook.MailItem, groupId As System.String) As System.Boolean
        If Not System.String.IsNullOrWhiteSpace(groupId) AndAlso _apAutoDeleteProtectedGroups.Contains(groupId) Then Return True
        Try
            Dim id = mi.EntryID
            Return _apQueuedOrProcessingEntryIds.ContainsKey(id) OrElse _apPendingApprovals.ContainsKey(id) OrElse
                System.String.Equals(id, _apCurrentProcessingEntryId, System.StringComparison.OrdinalIgnoreCase)
        Catch ex As System.Exception
            Return True
        End Try
    End Function

    Private Function IsRecognizedAutoDeleteMail(mi As Microsoft.Office.Interop.Outlook.MailItem, ByRef isOwnOutgoing As System.Boolean) As System.Boolean
        isOwnOutgoing = False
        Dim categorized As System.Boolean = False
        Try
            categorized = If(mi.Categories, "").Split(New System.Char() {","c, ";"c}, System.StringSplitOptions.RemoveEmptyEntries).
                Any(Function(value) value.Trim().Equals(AP_CategoryName, System.StringComparison.OrdinalIgnoreCase))
        Catch ex As System.Exception
        End Try
        If ReadAutoPilotReplyMarker(mi).Length > 0 Then
            Dim address As System.String = ""
            Dim sender As Microsoft.Office.Interop.Outlook.AddressEntry = Nothing
            Dim exchangeUser As Microsoft.Office.Interop.Outlook.ExchangeUser = Nothing
            Try
                address = If(mi.SenderEmailAddress, "")
                If mi.SenderEmailType = "EX" Then
                    sender = mi.Sender
                    If sender IsNot Nothing Then
                        exchangeUser = sender.GetExchangeUser()
                        If exchangeUser IsNot Nothing Then address = If(exchangeUser.PrimarySmtpAddress, "")
                    End If
                End If
                isOwnOutgoing = _apAutoDeleteSendingAddresses.Contains(address.Trim())
            Catch ex As System.Exception
            Finally
                If exchangeUser IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(exchangeUser) Then System.Runtime.InteropServices.Marshal.ReleaseComObject(exchangeUser)
                If sender IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(sender) Then System.Runtime.InteropServices.Marshal.ReleaseComObject(sender)
            End Try
        End If
        Return categorized OrElse isOwnOutgoing
    End Function

    Private Function TryGetNamedStringProperty(mi As MailItem, propertyName As String, ByRef value As String) As Boolean
        value = Nothing
        If mi Is Nothing Then Return False
        Try
            Dim raw = mi.PropertyAccessor.GetProperty(propertyName)
            If raw IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(raw.ToString()) Then
                value = raw.ToString()
                Return True
            End If
        Catch ex As System.Exception
        End Try
        If Not propertyName.StartsWith("http://schemas.microsoft.com/mapi/string/{00020386-0000-0000-C000-000000000046}/X-RedInk-AutoDelete", System.StringComparison.Ordinal) Then Return False
        Dim headerName = propertyName.Substring(propertyName.LastIndexOf("/"c) + 1)
        Dim values = ReadTransportHeaderValues(ReadAutoPilotTransportHeaders(mi), headerName).
            Select(Function(raw) raw.Trim()).Distinct(System.StringComparer.Ordinal).ToList()
        If values.Count <> 1 OrElse values(0) = "" Then Return False
        value = values(0)
        Return True
    End Function

    Private Function TryParseCleanupUtcValue(raw As String, ByRef value As DateTime) As Boolean
        value = DateTime.MinValue
        If String.IsNullOrWhiteSpace(raw) Then Return False

        Dim parsed As DateTime

        If DateTime.TryParseExact(
            raw,
            "o",
            CultureInfo.InvariantCulture,
            DateTimeStyles.RoundtripKind,
            parsed) Then

            value = parsed.ToUniversalTime()
            Return True
        End If

        If DateTime.TryParse(
            raw,
            CultureInfo.InvariantCulture,
            DateTimeStyles.AssumeUniversal Or DateTimeStyles.AdjustToUniversal,
            parsed) Then

            value = parsed.ToUniversalTime()
            Return True
        End If

        Return False
    End Function

    Private Function TryGetNamedDateUtcProperty(mi As MailItem, propertyName As String, ByRef value As DateTime) As Boolean
        value = DateTime.MinValue

        Dim raw As String = Nothing
        If Not TryGetNamedStringProperty(mi, propertyName, raw) Then Return False

        Return TryParseCleanupUtcValue(raw, value)
    End Function

End Class
