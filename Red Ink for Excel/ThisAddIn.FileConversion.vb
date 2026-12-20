' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.FileConversion.vb
' Purpose:
'   Loads the native PDFium dependency for Excel file conversion.
'
' Architecture:
'   Checks the add-in and host directories for the matching process architecture before using
'   the shared conversion adapter.
' =============================================================================

Option Explicit On
Option Strict On

Partial Public Class ThisAddIn
    Private Shared ReadOnly ConversionPdfiumGate As New System.Object()
    Private Shared conversionPdfiumModule As System.IntPtr

    <System.Runtime.InteropServices.DllImport("kernel32.dll", EntryPoint:="LoadLibraryW", ExactSpelling:=True,
        CharSet:=System.Runtime.InteropServices.CharSet.Unicode, SetLastError:=True)>
    Private Shared Function LoadConversionLibrary(path As System.String) As System.IntPtr
    End Function

    Private Shared Sub EnsureConversionPdfiumLoaded()
        ' Hold one successful native reference for the add-in lifetime. A failed probe is retryable.
        SyncLock ConversionPdfiumGate
            If conversionPdfiumModule <> System.IntPtr.Zero Then Return
            Dim assemblyDirectory As System.String = System.IO.Path.GetDirectoryName(GetType(ThisAddIn).Assembly.Location)
            Dim architecture As System.String = If(System.Environment.Is64BitProcess, "x64", "x86")
            Dim failures As New System.Collections.Generic.List(Of System.String)()
            For Each directory As System.String In New System.String() {assemblyDirectory, System.AppDomain.CurrentDomain.BaseDirectory}
                If System.String.IsNullOrEmpty(directory) Then Continue For
                For Each relativePath As System.String In New System.String() {System.IO.Path.Combine(architecture, "pdfium.dll"), "pdfium.dll"}
                    Dim candidate As System.String = System.IO.Path.Combine(directory, relativePath)
                    If Not System.IO.File.Exists(candidate) Then Continue For
                    conversionPdfiumModule = LoadConversionLibrary(candidate)
                    If conversionPdfiumModule <> System.IntPtr.Zero Then Return
                    Dim code As System.Int32 = System.Runtime.InteropServices.Marshal.GetLastWin32Error()
                    failures.Add($"{candidate} (Win32 {code}: {New System.ComponentModel.Win32Exception(code).Message})")
                Next
            Next
            If failures.Count > 0 Then
                Throw New System.DllNotFoundException($"Could not load PDFium for {architecture} Excel. Check the native DLL and its dependencies. " &
                                                     System.String.Join(" | ", failures))
            End If
            Throw New System.IO.FileNotFoundException($"Cannot find pdfium.dll for {architecture} Excel. Restore the PdfiumViewer native packages and rebuild Excel.")
        End SyncLock
    End Sub
End Class
