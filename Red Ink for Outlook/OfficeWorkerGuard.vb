' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: OfficeWorkerGuard.vb
' Purpose: Bound unattended Office modal waits while preserving interactive Office sessions.
' Architecture: Pin the private process identified by its COM window. Observe native
' windows from a timer independent of the STA, including while a COM call blocks.
' =============================================================================
Option Strict On

Friend NotInheritable Class OfficeWorkerGuard
    Implements System.IDisposable
    Private Delegate Function WindowCallback(window As System.IntPtr, state As System.IntPtr) As Boolean
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function EnumWindows(callback As WindowCallback, state As System.IntPtr) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function GetWindowThreadProcessId(window As System.IntPtr, ByRef pid As UInteger) As UInteger
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function IsWindowEnabled(window As System.IntPtr) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function IsWindowVisible(window As System.IntPtr) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function GetWindow(window As System.IntPtr, command As UInteger) As System.IntPtr
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Shared Function GetClassName(window As System.IntPtr, name As System.Text.StringBuilder, capacity As Integer) As Integer
    End Function
    <System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError:=True)>
    Private Shared Function TerminateProcess(handle As System.IntPtr, code As UInteger) As Boolean
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Shared Function IsHungAppWindow(window As System.IntPtr) As Boolean
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Shared Function GetWindowText(window As System.IntPtr, title As System.Text.StringBuilder, capacity As Integer) As Integer
    End Function

    Private ReadOnly gate As New Object()
    Private ReadOnly elapsed As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
    Private ReadOnly worker As System.Diagnostics.Process
    Private ReadOnly handle As System.IntPtr
    Private ReadOnly monitorMainWindow As System.Boolean
    Private ReadOnly mainWindow As System.IntPtr
    Private ReadOnly workerId As UInteger
    Private timer As System.Threading.Timer
    Private dialogSince As Long = -1
    Private hungSince As Long = -1
    Private stoppedReason As String
    Private disposed As Boolean
    Public Sub New(window As System.IntPtr, expectedProcess As System.String, beforeActivation As System.DateTime)
        monitorMainWindow = expectedProcess.Equals("EXCEL", System.StringComparison.OrdinalIgnoreCase)
        mainWindow = window
        Dim pid As UInteger
        If mainWindow = System.IntPtr.Zero OrElse GetWindowThreadProcessId(mainWindow, pid) = 0 Then
            Throw New System.InvalidOperationException("Office did not provide a worker window.")
        End If
        workerId = pid
        worker = System.Diagnostics.Process.GetProcessById(CInt(pid))
        Try
            If Not worker.ProcessName.Equals(expectedProcess, System.StringComparison.OrdinalIgnoreCase) OrElse
               worker.StartTime.ToUniversalTime() < beforeActivation Then
                Throw New System.InvalidOperationException("Office did not start a separate worker process.")
            End If
            handle = worker.Handle
            timer = New System.Threading.Timer(AddressOf Observe, Nothing, 500, 500)
        Catch
            worker.Dispose()
            Throw
        End Try
    End Sub

    Friend ReadOnly Property ProcessIdentity As System.UInt32
        Get
            Return workerId
        End Get
    End Property

    Public ReadOnly Property Failure As System.String
        Get
            SyncLock gate
                Return stoppedReason
            End SyncLock
        End Get
    End Property

    ' Hidden documents can have no Word.Window. In that case challenge only this
    ' private application's hidden native frame, without activating any window.
    Private Shared Function HiddenWordFrame(marker As System.String) As System.IntPtr
        Dim result As System.IntPtr = System.IntPtr.Zero
        Dim multiple As System.Boolean = False
        Dim complete = EnumWindows(
            Function(candidate, unused)
                If IsWindowVisible(candidate) Then Return True
                Dim className As New System.Text.StringBuilder(64)
                If GetClassName(candidate, className, className.Capacity) = 0 OrElse
                   Not System.String.Equals(className.ToString(), "OpusApp", System.StringComparison.Ordinal) Then Return True
                Dim title As New System.Text.StringBuilder(512)
                If GetWindowText(candidate, title, title.Capacity) = 0 OrElse
                   title.ToString().IndexOf(marker, System.StringComparison.Ordinal) < 0 Then Return True
                If result <> System.IntPtr.Zero Then multiple = True
                result = candidate
                Return True
            End Function, System.IntPtr.Zero)
        Return If(complete AndAlso Not multiple, result, System.IntPtr.Zero)
    End Function

    Private Shared Function IdentifyHiddenWordFrame(app As Microsoft.Office.Interop.Word.Application) As System.IntPtr
        If app.Visible Then Return System.IntPtr.Zero
        Dim original As System.String = app.Caption
        Dim confirmed As System.IntPtr = System.IntPtr.Zero
        Try
            For pass As System.Int32 = 1 To 2
                Dim marker = System.Guid.NewGuid().ToString("N")
                app.Caption = marker
                Dim found As System.IntPtr = System.IntPtr.Zero
                For Each delay As System.Int32 In New System.Int32() {0, 50, 100, 200}
                    If delay > 0 Then System.Threading.Thread.Sleep(delay)
                    found = HiddenWordFrame(marker)
                    If found <> System.IntPtr.Zero Then Exit For
                Next
                If found = System.IntPtr.Zero OrElse (pass = 2 AndAlso found <> confirmed) Then Return System.IntPtr.Zero
                confirmed = found
            Next
        Finally
            app.Caption = original
        End Try
        Return If(IsWindowVisible(confirmed), System.IntPtr.Zero, confirmed)
    End Function

    Public Shared Function StartWord(ByRef app As Microsoft.Office.Interop.Word.Application,
                                     Optional ByRef phase As System.String = Nothing) As OfficeWorkerGuard
        phase = "word_worker_create"
        Dim started = System.DateTime.UtcNow
        app = New Microsoft.Office.Interop.Word.Application()
        Global.SharedLibrary.SharedLibrary.SharedMethods.SecurePrivateWord(app)
        ' Word exposes HWND on Window. Obtain it before opening any task document.
        Dim probe As Microsoft.Office.Interop.Word.Document = Nothing
        Dim windows As Microsoft.Office.Interop.Word.Windows = Nothing
        Dim window As Microsoft.Office.Interop.Word.Window = Nothing
        Dim guard As OfficeWorkerGuard = Nothing
        Dim startupComplete As System.Boolean = False
        Dim elapsedStartup = System.Diagnostics.Stopwatch.StartNew()
        Dim attempt As System.Int32 = 0
        Dim windowCount As System.Int32 = 0
        Dim probeState As System.String = "add"
        Dim probeError As System.String = ""
        Try
            phase = "word_worker_probe"
            ' Some Word builds expose a document window only for a visible probe.
            ' Keep the private application hidden while obtaining the window handle.
            probe = app.Documents.Add(Visible:=True)
            If app.Visible Then app.Visible = False
            ' Re-query the same probe on its owning STA. Never create a second application,
            ' borrow an active window or infer a process from a process-list difference.
            Dim hwnd As System.Int32 = 0
            Dim wait = System.Diagnostics.Stopwatch.StartNew()
            For Each delay As System.Int32 In New System.Int32() {0, 50, 100, 200, 400}
                If delay > 0 Then
                    If wait.ElapsedMilliseconds + delay > 1000 Then Exit For
                    System.Threading.Thread.Sleep(delay)
                End If
                attempt += 1
                phase = "word_worker_windows"
                probeState = "collection"
                windows = probe.Windows
                probeState = "count"
                windowCount = If(windows Is Nothing, 0, windows.Count)
                probeState = If(windows Is Nothing, "missing_collection", "empty_collection")
                If windowCount > 0 Then
                    phase = "word_worker_window"
                    probeState = "lookup"
                    window = windows(1)
                    probeState = "missing_window"
                    If window IsNot Nothing Then
                        phase = "word_worker_identity"
                        probeState = "handle"
                        hwnd = window.Hwnd
                        probeState = If(hwnd = 0, "zero_handle", "handle_found")
                        If hwnd <> 0 Then Exit For
                    End If
                End If
                ReleaseWordProbe(window)
                window = Nothing
                ReleaseWordProbe(windows)
                windows = Nothing
            Next
            Dim workerWindow As New System.IntPtr(hwnd)
            If workerWindow = System.IntPtr.Zero Then
                phase = "word_worker_hidden"
                probeState = "hidden_frame"
                workerWindow = IdentifyHiddenWordFrame(app)
                If workerWindow = System.IntPtr.Zero Then Throw New System.InvalidOperationException("Word returned no verifiable private startup window.")
                System.Diagnostics.Trace.TraceInformation("Private Word worker identified through its hidden frame.")
            End If
            phase = "word_worker_identity"
            guard = New OfficeWorkerGuard(workerWindow, "WINWORD", started)
            probeState = If(hwnd = 0, "verified_hidden_frame", "verified")
            phase = "word_worker_close_probe"
            probe.Close(SaveChanges:=False)
            startupComplete = True
            Return guard
        Catch startupError As System.Exception
            If TypeOf startupError Is System.Runtime.InteropServices.COMException Then
                probeError = "; probeComHResult=" & startupError.HResult.ToString("X8", System.Globalization.CultureInfo.InvariantCulture)
            End If
            If guard IsNot Nothing Then guard.Dispose()
            If probe IsNot Nothing AndAlso phase <> "word_worker_close_probe" Then
                Try
                    probe.Close(SaveChanges:=False)
                Catch cleanup As System.Exception
                    System.Diagnostics.Trace.WriteLine("[AutoPilot Office] Startup document cleanup HRESULT=" & cleanup.HResult.ToString("X8"))
                End Try
            End If
            Throw
        Finally
            ReleaseWordProbe(window)
            ReleaseWordProbe(windows)
            ReleaseWordProbe(probe)
            Try
                ThisAddIn.ToolingFileLogger.LogDiag("Recovery evidence; phase=word_worker_start; stage=" & phase &
                    "; attempt=" & attempt.ToString() & "; windowCount=" & windowCount.ToString() &
                    "; elapsedMs=" & elapsedStartup.ElapsedMilliseconds.ToString() &
                    "; success=" & startupComplete.ToString() & "; probeState=" & probeState & probeError)
            Catch logError As System.Exception
                System.Diagnostics.Trace.TraceWarning(logError.GetType().FullName)
            End Try
        End Try
    End Function

    Private Shared Sub ReleaseWordProbe(value As System.Object)
        If value Is Nothing Then Return
        Try
            System.Runtime.InteropServices.Marshal.ReleaseComObject(value)
        Catch cleanup As System.Exception
            System.Diagnostics.Trace.WriteLine("[AutoPilot Office] Release probe HRESULT=" & cleanup.HResult.ToString("X8"))
        End Try
    End Sub

    Private Function HasDialog(ByRef detail As System.String) As Boolean
        Dim found As Boolean
        Dim description As System.String = Nothing
        EnumWindows(Function(window, unused)
                        Dim pid As UInteger
                        GetWindowThreadProcessId(window, pid)
                        If monitorMainWindow AndAlso window = mainWindow Then Return True
                        Dim owner = GetWindow(window, 4UI) ' GW_OWNER
                        Dim visible = IsWindowVisible(window)
                        Dim ownerPid As UInteger
                        If owner <> System.IntPtr.Zero Then GetWindowThreadProcessId(owner, ownerPid)
                        Dim blockedOwner = ownerPid = workerId AndAlso Not IsWindowEnabled(owner)
                        If pid <> workerId AndAlso Not blockedOwner Then Return True
                        Dim name As New System.Text.StringBuilder(128)
                        GetClassName(window, name, name.Capacity)
                        ' A disabled Office main window can also own hidden non-modal helpers.
                        found = (name.ToString() = "#32770" AndAlso (visible OrElse blockedOwner)) OrElse
                                (blockedOwner AndAlso visible AndAlso IsWindowEnabled(window))
                        If found Then
                            Dim title As New System.Text.StringBuilder(256)
                            GetWindowText(window, title, title.Capacity)
                            description = "class=" & name.ToString() & ", title=" & title.ToString().Replace(vbCr, " ").Replace(vbLf, " ")
                        End If
                        Return Not found
                    End Function, System.IntPtr.Zero)
        detail = description
        Return found
    End Function

    Private Sub Observe(state As Object)
        SyncLock gate
            If disposed OrElse stoppedReason IsNot Nothing Then Return
            Try
                If worker.HasExited Then Return
                Dim now = elapsed.ElapsedMilliseconds
                Dim reason As String = Nothing
                Dim windowDetail As System.String = Nothing
                If HasDialog(windowDetail) Then
                    If dialogSince < 0 Then dialogSince = now
                    If now - dialogSince >= 3000 Then reason = worker.ProcessName & " requested input in an unattended operation."
                Else
                    dialogSince = -1
                End If
                Dim currentPid As UInteger
                If monitorMainWindow AndAlso GetWindowThreadProcessId(mainWindow, currentPid) <> 0 AndAlso currentPid = workerId AndAlso IsHungAppWindow(mainWindow) Then
                    If hungSince < 0 Then hungSince = now
                    If now - hungSince >= 30L * 60 * 1000 Then reason = worker.ProcessName & " stopped responding for 30 minutes."
                Else
                    hungSince = -1
                End If
                If reason IsNot Nothing Then
                    System.Diagnostics.Trace.WriteLine("[AutoPilot Office] " & reason & " " & windowDetail)
                    If TerminateProcess(handle, 1UI) Then stoppedReason = reason
                End If
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("[AutoPilot Office] " & ex.Message)
            End Try
        End SyncLock
    End Sub

    Public Sub Dispose() Implements System.IDisposable.Dispose
        SyncLock gate
            If disposed Then Return
            disposed = True
            timer.Dispose()
            worker.Dispose()
        End SyncLock
    End Sub
End Class
