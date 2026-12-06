' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: UnattendedExcel.vb
' Purpose: Run Outlook workbook operations in a dedicated, noninteractive Excel process.
' Architecture: The caller keeps COM on its STA. An independent timer observes only the
' verified worker's native windows and pinned process handle, including during close.
' =============================================================================
Option Strict On

Friend NotInheritable Class UnattendedExcel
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

    Private ReadOnly filterLease As System.IDisposable
    Private cleanupDetail As System.String
    Private ReadOnly gate As New Object()
    Private ReadOnly elapsed As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
    Private ReadOnly worker As System.Diagnostics.Process
    Private ReadOnly handle As System.IntPtr
    Private ReadOnly mainWindow As System.IntPtr
    Private ReadOnly workerId As UInteger
    Private timer As System.Threading.Timer
    Private dialogSince As Long = -1
    Private hungSince As Long = -1
    Private stoppedReason As String
    Private disposed As Boolean
    Public ReadOnly Property App As Microsoft.Office.Interop.Excel.Application

    Public Sub New(Optional useAutomaticCalculation As Boolean = False)
        Dim beforeActivation = System.DateTime.UtcNow
        filterLease = ThisAddIn.OleMessageFilter.BeginExcelRetry()
        Try
            App = New Microsoft.Office.Interop.Excel.Application()
            mainWindow = New System.IntPtr(App.Hwnd)
            Dim pid As UInteger
            If mainWindow = System.IntPtr.Zero OrElse GetWindowThreadProcessId(mainWindow, pid) = 0 Then
                Throw New System.InvalidOperationException("Excel did not provide a worker window.")
            End If
            workerId = pid
            worker = System.Diagnostics.Process.GetProcessById(CInt(pid))
            If Not worker.ProcessName.Equals("EXCEL", System.StringComparison.OrdinalIgnoreCase) OrElse
               worker.StartTime.ToUniversalTime() < beforeActivation Then
                Throw New System.InvalidOperationException("Excel did not start a separate worker process.")
            End If
            handle = worker.Handle
            timer = New System.Threading.Timer(AddressOf Observe, Nothing, 500, 500)
            App.DisplayAlerts = False
            App.EnableEvents = False
            App.AskToUpdateLinks = False
            ' Excel PIA 16 types this property with Office 16; the VSTO host uses Office 15.
            ' Set the documented enumeration value through Excel's IDispatch property.
            Dim macroPolicy As Integer = CInt(Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable)
            Microsoft.VisualBasic.Interaction.CallByName(App, "AutomationSecurity", Microsoft.VisualBasic.CallType.Let, macroPolicy)
            App.Interactive = False
            App.Visible = False
            App.ScreenUpdating = False
            If useAutomaticCalculation Then
                Try
                    App.Calculation = Microsoft.Office.Interop.Excel.XlCalculation.xlCalculationAutomatic
                Catch ex As System.Runtime.InteropServices.COMException
                    System.Diagnostics.Debug.WriteLine(ex.Message)
                End Try
            End If
        Catch
            Dispose()
            Throw
        End Try
    End Sub

    Private Function HasDialog(ByRef detail As System.String) As Boolean
        Dim found As Boolean
        Dim description As System.String = Nothing
        EnumWindows(Function(window, unused)
                        Dim pid As UInteger
                        GetWindowThreadProcessId(window, pid)
                        If window = mainWindow Then Return True
                        Dim owner = GetWindow(window, 4UI) ' GW_OWNER
                        Dim visible = IsWindowVisible(window)
                        Dim ownerPid As UInteger
                        If owner <> System.IntPtr.Zero Then GetWindowThreadProcessId(owner, ownerPid)
                        Dim blockedOwner = ownerPid = workerId AndAlso Not IsWindowEnabled(owner)
                        If pid <> workerId AndAlso Not blockedOwner Then Return True
                        Dim name As New System.Text.StringBuilder(128)
                        GetClassName(window, name, name.Capacity)
                        ' A disabled Excel main window can also own hidden non-modal helpers.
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
                    If now - dialogSince >= 3000 Then reason = "Excel requested input in an unattended operation."
                Else
                    dialogSince = -1
                End If
                If IsHungAppWindow(mainWindow) Then
                    If hungSince < 0 Then hungSince = now
                    If now - hungSince >= 30L * 60 * 1000 Then reason = "The unattended Excel worker stopped responding for 30 minutes."
                Else
                    hungSince = -1
                End If
                If reason IsNot Nothing Then
                    System.Diagnostics.Trace.WriteLine("[AutoPilot Excel] " & reason & " " & windowDetail)
                    If TerminateProcess(handle, 1UI) Then stoppedReason = reason
                End If
            Catch ex As System.Exception
                System.Diagnostics.Debug.WriteLine("[AutoPilot Excel] " & ex.Message)
            End Try
        End SyncLock
    End Sub

    Public Function OpenWorkbook(path As String, isReadOnly As Boolean) As Microsoft.Office.Interop.Excel.Workbook
        Dim book = App.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=isReadOnly,
                                  Password:="", WriteResPassword:="", Notify:=False,
                                  IgnoreReadOnlyRecommended:=True, AddToMru:=False)
        Try
            Dim wait = System.Diagnostics.Stopwatch.StartNew()
            Do
                If App.Ready AndAlso (App.CalculationState = Microsoft.Office.Interop.Excel.XlCalculationState.xlDone OrElse
                                      App.Calculation = Microsoft.Office.Interop.Excel.XlCalculation.xlCalculationManual) Then Return book
                If wait.ElapsedMilliseconds >= 30000 Then Throw New System.TimeoutException("The private Excel workbook did not become ready within 30 seconds.")
                System.Threading.Thread.Sleep(100)
            Loop
        Catch
            CloseWorkbook(book)
            Throw
        End Try
    End Function

    Public Sub SaveWorkbook(ByRef book As Microsoft.Office.Interop.Excel.Workbook, destination As String, format As Microsoft.Office.Interop.Excel.XlFileFormat,
                            Optional replaceExisting As Boolean = False)
        Dim temporary = System.IO.Path.Combine(System.IO.Path.GetDirectoryName(destination),
                                               "~ri" & System.Guid.NewGuid().ToString("N").Substring(0, 10) & System.IO.Path.GetExtension(destination))
        Try
            book.SaveAs(temporary, format)
            book.Close(SaveChanges:=False)
            System.Runtime.InteropServices.Marshal.ReleaseComObject(book)
            book = Nothing
            ' Complete guarded shutdown before making the file available to other callers.
            Dispose()
            If stoppedReason IsNot Nothing Then Throw New System.InvalidOperationException(stoppedReason)
            If replaceExisting Then
                System.IO.File.Replace(temporary, destination, Nothing)
            Else
                System.IO.File.Move(temporary, destination)
            End If
        Finally
            Try
                System.IO.File.Delete(temporary)
            Catch ex As System.Exception
                RecordCleanup("Remove temporary workbook", ex)
            End Try
        End Try
    End Sub

    Public Function CloseWorkbook(book As Microsoft.Office.Interop.Excel.Workbook) As System.String
        Try
            If book IsNot Nothing Then
                Try
                    book.Close(SaveChanges:=False)
                Finally
                    ReleaseOwned(book)
                End Try
            End If
        Catch ex As System.Exception
            RecordCleanup("Close", ex)
        Finally
            Dispose()
        End Try
        Return cleanupDetail
    End Function

    Private Sub RecordCleanup(operation As System.String, ex As System.Exception)
        Dim detail = operation & ": " & ex.GetType().Name & " (0x" & ex.HResult.ToString("X8") & ") " & ex.Message
        cleanupDetail = If(System.String.IsNullOrEmpty(cleanupDetail), detail, cleanupDetail & " | " & detail)
        System.Diagnostics.Trace.WriteLine("[AutoPilot Excel] " & detail)
    End Sub

    Private Sub ReleaseOwned(value As System.Object)
        Try
            If value IsNot Nothing AndAlso System.Runtime.InteropServices.Marshal.IsComObject(value) Then
                System.Runtime.InteropServices.Marshal.ReleaseComObject(value)
            End If
        Catch ex As System.Exception
            RecordCleanup("Release", ex)
        End Try
    End Sub

    Public Sub Dispose() Implements System.IDisposable.Dispose
        If disposed Then Return
        Try
            If handle <> System.IntPtr.Zero Then App.Quit()
        Catch ex As System.Exception
            RecordCleanup("Quit", ex)
        Finally
            SyncLock gate
                disposed = True
                If timer IsNot Nothing Then timer.Dispose()
                If worker IsNot Nothing Then worker.Dispose()
                If stoppedReason IsNot Nothing Then RecordCleanup("Watchdog", New System.InvalidOperationException(stoppedReason))
            End SyncLock
            ReleaseOwned(App)
            Try
                If filterLease IsNot Nothing Then filterLease.Dispose()
            Catch ex As System.Exception
                RecordCleanup("Restore OLE filter", ex)
            End Try
        End Try
    End Sub
End Class
