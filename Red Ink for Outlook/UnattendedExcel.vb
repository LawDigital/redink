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

    Private ReadOnly filterLease As System.IDisposable
    Private cleanupDetail As System.String
    Private guard As OfficeWorkerGuard
    Private disposed As System.Boolean
    Friend ReadOnly Property ProcessIdentity As System.UInt32
        Get
            Return If(guard Is Nothing, 0UI, guard.ProcessIdentity)
        End Get
    End Property

    Friend ReadOnly Property WatchdogStoppedWorker As System.Boolean
        Get
            Return guard IsNot Nothing AndAlso guard.Failure IsNot Nothing
        End Get
    End Property

    Public ReadOnly Property App As Microsoft.Office.Interop.Excel.Application

    Public Sub New(Optional useAutomaticCalculation As Boolean = False)
        Dim beforeActivation = System.DateTime.UtcNow
        filterLease = ThisAddIn.OleMessageFilter.BeginExcelRetry()
        Try
            App = New Microsoft.Office.Interop.Excel.Application()
            guard = New OfficeWorkerGuard(New System.IntPtr(App.Hwnd), "EXCEL", beforeActivation)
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
            If guard.Failure IsNot Nothing Then Throw New System.InvalidOperationException(guard.Failure)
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
            If guard IsNot Nothing Then App.Quit()
        Catch ex As System.Exception
            RecordCleanup("Quit", ex)
        Finally
            disposed = True
            If guard IsNot Nothing Then
                guard.Dispose()
                If guard.Failure IsNot Nothing Then RecordCleanup("Watchdog", New System.InvalidOperationException(guard.Failure))
            End If
            ReleaseOwned(App)
            Try
                If filterLease IsNot Nothing Then filterLease.Dispose()
            Catch ex As System.Exception
                RecordCleanup("Restore OLE filter", ex)
            End Try
        End Try
    End Sub
End Class
