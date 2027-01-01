' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: WindowFront.vb
' Purpose: 2.1.16 (DARO UID 2237, BUG-13927): one shared way to bring an Ask Inky window to the front.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Before, every caller had its own BringToFront/Activate/TopMost mix, and a second start or a set-up link only set a
' signal: the running Ask Inky was not the foreground process, so Windows refused SetForegroundWindow and the window
' stayed behind. Now: (1) the starting process (it owns the foreground right, the person just clicked) passes that
' right to the running Ask Inky (AllowSetForegroundWindow) before it signals; (2) Bring restores a minimized window,
' tries SetForegroundWindow, then joins the input queue of the current foreground thread for the switch, then a short
' TopMost pulse, and flashes the taskbar button only as the last resort. (3) While dictation is typing into another
' application, windows that open by themselves never take the focus (taskbar flash only); a hotkey or tray click of
' the person still brings the window.
Friend Module WindowFront
    Private Const ASFW_ANY As Integer = -1
    Private Const SW_RESTORE As Integer = 9
    Private Const FLASHW_ALL As UInteger = 3UI
    Private Const FLASHW_TIMERNOFG As UInteger = 12UI

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure FLASHWINFO
        Public cbSize As UInteger
        Public hwnd As System.IntPtr
        Public dwFlags As UInteger
        Public uCount As UInteger
        Public dwTimeout As UInteger
    End Structure

    <System.Runtime.InteropServices.DllImport("user32.dll", SetLastError:=True)>
    Private Function AllowSetForegroundWindow(processId As Integer) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function AttachThreadInput(attach As UInteger, attachTo As UInteger, doAttach As Boolean) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("kernel32.dll")>
    Private Function GetCurrentThreadId() As UInteger
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function ShowWindow(hWnd As System.IntPtr, command As Integer) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function IsIconic(hWnd As System.IntPtr) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function BringWindowToTop(hWnd As System.IntPtr) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function FlashWindowEx(ByRef info As FLASHWINFO) As Boolean
    End Function

    ' True while the dictation receiver has an active session (set by AssistantContext from the receiver state).
    Friend Property DictationTyping As Boolean

    ' 2.1.16 (W911 check S3-1): set BEFORE one of our windows comes to the front during dictation, so the typer pauses
    ' first (no keystroke can land in our window in the moment of the switch). Afterwards the own-window check holds it.
    Private holdUntil As Long
    Friend Sub PauseTyping(milliseconds As Integer)
        System.Threading.Volatile.Write(holdUntil, System.Environment.TickCount64 + milliseconds)
    End Sub

    Friend Function TypingHeld() As Boolean
        Return System.Environment.TickCount64 < System.Threading.Volatile.Read(holdUntil)
    End Function

    ' Second start (Start menu, installer, set-up/connect link): give the running Ask Inky of this session the right to
    ' come to the front. Only processes of the same program and session are named; never ASFW_ANY.
    Friend Function PassForegroundToRunningInstance() As Integer
        Dim granted As Integer = 0
        Try
            Using self As System.Diagnostics.Process = System.Diagnostics.Process.GetCurrentProcess()
                Dim ownPath As String = System.Environment.ProcessPath
                ' 2.1.28 (W1040 round 3, S3-1): only the process named last keeps the right. The reader process has the same
                ' program file but always starts after the Ask Inky it belongs to: newest first, the oldest (Ask Inky) last.
                For Each other As System.Diagnostics.Process In NewestFirst(System.Diagnostics.Process.GetProcessesByName(self.ProcessName))
                    Using other
                        ' 2.1.17 (check-2116 S4-2): only the real Ask Inky (same program file), not any process of that name.
                        If other.Id <> self.Id AndAlso other.SessionId = self.SessionId AndAlso SameProgram(other, ownPath) AndAlso
                           AllowSetForegroundWindow(other.Id) Then granted += 1
                    End Using
                Next
            End Using
        Catch ex As System.Exception
            ClientLog.Write("instance.foreground.grant.failed", ex)
        End Try
        Return granted
    End Function

    Friend Function NewestFirst(processes As System.Diagnostics.Process()) As System.Diagnostics.Process()
        Return System.Linq.Enumerable.ToArray(System.Linq.Enumerable.OrderByDescending(processes, AddressOf StartedAt))
    End Function

    Private Function StartedAt(target As System.Diagnostics.Process) As System.DateTime
        Try
            Return target.StartTime
        Catch ex As System.Exception
            Return System.DateTime.MaxValue                       ' unreadable (other user, ended): never the last one
        End Try
    End Function

    ' Same program file as this process (full path, case-insensitive). Unreadable (other user, access refused) = no.
    Friend Function SameProgram(other As System.Diagnostics.Process, ownPath As String) As Boolean
        If String.IsNullOrEmpty(ownPath) Then Return False
        Try
            Dim path As String = other.MainModule?.FileName
            Return Not String.IsNullOrEmpty(path) AndAlso String.Equals(System.IO.Path.GetFullPath(path), System.IO.Path.GetFullPath(ownPath), System.StringComparison.OrdinalIgnoreCase)
        Catch ex As System.Exception
            Return False
        End Try
    End Function

    ' personAction = hotkey, tray menu or the person's own second start: always bring the window.
    ' Otherwise (a window that opens by itself, e.g. after a set-up step) it does not take the focus while dictation
    ' types into another application; the taskbar button flashes instead.
    Friend Function Bring(target As System.Windows.Forms.Form, personAction As Boolean) As String
        If target Is Nothing OrElse target.IsDisposed Then Return "none"
        If personAction AndAlso DictationTyping Then
            PauseTyping(2000)                              ' S3-1: typing pauses before our window takes the focus
            ClientLog.Write("window.foreground.typing-paused")
        End If
        Try
            If Not target.Visible Then target.Show()
            Dim handle As System.IntPtr = target.Handle
            If Not personAction AndAlso DictationTyping Then
                Flash(handle)
                ClientLog.Write("window.foreground.held-dictation")
                Return "held"
            End If
            If target.WindowState = System.Windows.Forms.FormWindowState.Minimized OrElse IsIconic(handle) Then ShowWindow(handle, SW_RESTORE)
            target.BringToFront()
            If Native.SetForegroundWindow(handle) AndAlso Native.GetForegroundWindow() = handle Then
                target.Activate()
                Return "direct"
            End If
            ' Join the input queue of the thread that owns the foreground for the switch (no keystroke is sent).
            Dim foreground As System.IntPtr = Native.GetForegroundWindow()
            Dim pid As UInteger
            Dim foreignThread As UInteger = If(foreground = System.IntPtr.Zero, 0UI, Native.GetWindowThreadProcessId(foreground, pid))
            Dim ownThread As UInteger = GetCurrentThreadId()
            Dim attached As Boolean = foreignThread <> 0UI AndAlso foreignThread <> ownThread AndAlso AttachThreadInput(ownThread, foreignThread, True)
            Try
                BringWindowToTop(handle)
                Native.SetForegroundWindow(handle)
                target.Activate()
            Finally
                If attached AndAlso Not AttachThreadInput(ownThread, foreignThread, False) Then ClientLog.Write("window.foreground.detach-failed")
            End Try
            If Native.GetForegroundWindow() = handle Then Return "attach"
            Dim wasTopMost As Boolean = target.TopMost
            target.TopMost = True
            target.BringToFront()
            target.Activate()
            target.TopMost = wasTopMost
            If Native.GetForegroundWindow() = handle Then Return "topmost"
            Flash(handle)
            ClientLog.Write("window.foreground.flash-fallback")
            Return "flash"
        Catch ex As System.Exception
            ClientLog.Write("window.foreground.failed", ex)
            Return "failed"
        End Try
    End Function

    Private Sub Flash(handle As System.IntPtr)
        Dim info As New FLASHWINFO With {.cbSize = CUInt(System.Runtime.InteropServices.Marshal.SizeOf(GetType(FLASHWINFO))), .hwnd = handle,
                                         .dwFlags = FLASHW_ALL Or FLASHW_TIMERNOFG, .uCount = 0UI, .dwTimeout = 0UI}
        FlashWindowEx(info)
    End Sub
End Module
