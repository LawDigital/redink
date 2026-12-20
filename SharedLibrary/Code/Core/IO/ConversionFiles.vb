' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ConversionFiles.vb
' Purpose: Access long local and UNC conversion and analysis paths independently of Office path switches.
' Analysis uses cancellable directory traversal and explicit text encodings.
' Architecture: Keep user paths unprefixed. Use extended Unicode paths only at the
' Windows I/O boundary. Legacy readers receive private, short-lived input copies.
' Restoring a misplaced extract always requires a new destination.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Namespace SharedLibrary
    Public NotInheritable Class ConversionFiles
        Private Sub New()
        End Sub

        Private Const DirectoryFlag As System.UInt32 = &H10UI
        Private Const LinkFlag As System.UInt32 = &H400UI

        <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
        Private Structure FileData
            Public Attributes, CreatedLow, CreatedHigh, AccessLow, AccessHigh As System.UInt32
            Public WrittenLow, WrittenHigh, SizeHigh, SizeLow As System.UInt32
        End Structure

        <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
        Private Structure FindData
            Public Info As FileData
            Public Reserved0, Reserved1 As System.UInt32
            <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst:=260)> Public Name As System.String
            <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst:=14)> Public Alternate As System.String
        End Structure

        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function GetFileAttributesExW(path As System.String, level As System.Int32, ByRef info As FileData) As System.Boolean
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function FindFirstFileW(pattern As System.String, ByRef data As FindData) As System.IntPtr
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function FindNextFileW(handle As System.IntPtr, ByRef data As FindData) As System.Boolean
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function FindClose(handle As System.IntPtr) As System.Boolean
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function CreateFileW(path As System.String, access As System.UInt32, sharing As System.UInt32,
                security As System.IntPtr, disposition As System.UInt32, flags As System.UInt32,
                template As System.IntPtr) As Global.Microsoft.Win32.SafeHandles.SafeFileHandle
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function CreateDirectoryW(path As System.String, security As System.IntPtr) As System.Boolean
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function DeleteFileW(path As System.String) As System.Boolean
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function MoveFileW(source As System.String, destination As System.String) As System.Boolean
        End Function
        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function ReplaceFileW(destination As System.String, replacement As System.String, backup As System.IntPtr,
                flags As System.UInt32, exclude As System.IntPtr, reserved As System.IntPtr) As System.Boolean
        End Function

        Private Shared Function Extended(path As System.String) As System.String
            Dim value = path.Replace("/"c, "\"c)
            If value.StartsWith("\\?\UNC\", System.StringComparison.OrdinalIgnoreCase) Then
                value = "\\" & value.Substring(8)
            ElseIf value.StartsWith("\\?\", System.StringComparison.Ordinal) Then
                value = value.Substring(4)
            End If
            Dim unc = value.StartsWith("\\", System.StringComparison.Ordinal)
            If (Not unc AndAlso Not System.Text.RegularExpressions.Regex.IsMatch(value, "^[a-zA-Z]:\\")) OrElse
                value.StartsWith("\\.\", System.StringComparison.Ordinal) OrElse value.IndexOf(System.Convert.ToChar(0)) >= 0 OrElse
                value.IndexOf(":"c, If(unc, 0, 2)) >= 0 OrElse System.Text.RegularExpressions.Regex.IsMatch(value, "(?:^|\\)\.{1,2}(?:\\|$)") Then
                Throw New System.IO.IOException("Conversion requires an absolute local or UNC path.")
            End If
            Return If(unc, "\\?\UNC\" & value.Substring(2), "\\?\" & value)
        End Function

        <System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, ExactSpelling:=True, SetLastError:=True)>
        Private Shared Function GetShortPathNameW(path As System.String, buffer As System.Text.StringBuilder, length As System.UInt32) As System.UInt32
        End Function

        ' A shell application may require a shorter form than the file reader.
        ' An alias, where available, points to the original. Do not open a copy.
        Public Shared Function ShellFilePath(path As System.String) As System.String
            Dim native = Extended(path)
            If path.Length < 260 Then Return path
            Dim buffer As New System.Text.StringBuilder(32768)
            Dim length = GetShortPathNameW(native, buffer, CUInt(buffer.Capacity))
            If length > 0UI AndAlso length < CUInt(buffer.Capacity) Then
                Dim aliasPath = buffer.ToString()
                If aliasPath.StartsWith("\\?\UNC\", System.StringComparison.OrdinalIgnoreCase) Then
                    aliasPath = "\\" & aliasPath.Substring(8)
                ElseIf aliasPath.StartsWith("\\?\", System.StringComparison.Ordinal) Then
                    aliasPath = aliasPath.Substring(4)
                End If
                If aliasPath.Length < 260 AndAlso System.String.Equals(System.IO.Path.GetExtension(aliasPath),
                        System.IO.Path.GetExtension(path), System.StringComparison.OrdinalIgnoreCase) Then Return aliasPath
            End If
            Return native
        End Function

        Private Shared Function Failure(code As System.Int32, path As System.String) As System.IO.IOException
            Dim cause As New System.ComponentModel.Win32Exception(code)
            Return New System.IO.IOException($"{cause.Message} (Win32 {code}, path length {path.Length})", cause)
        End Function

        Public Shared Function Parent(path As System.String) As System.String
            If path.Length < 240 Then Return System.IO.Path.GetDirectoryName(path)
            Dim i = path.LastIndexOfAny(New System.Char() {"\"c, "/"c})
            If i < 0 Then Throw New System.IO.IOException("Missing conversion folder.")
            Return path.Substring(0, If(i > 0 AndAlso path(i - 1) = ":"c, i + 1, i))
        End Function

        Private Shared Function Probe(path As System.String, ByRef data As FileData) As System.Boolean
            If GetFileAttributesExW(Extended(path), 0, data) Then Return True
            Dim code = System.Runtime.InteropServices.Marshal.GetLastWin32Error()
            If code = 2 OrElse code = 3 Then Return False
            Throw Failure(code, path)
        End Function

        Public Shared Function Exists(path As System.String, Optional folder As System.Boolean = False) As System.Boolean
            If path.Length < 240 Then Return If(folder, System.IO.Directory.Exists(path), System.IO.File.Exists(path))
            If System.IO.Path.GetFileName(path).Length > Global.SharedLibrary.Agents.FilePathBudget.MaximumComponentLength Then Return False
            Dim data As New FileData()
            Return Probe(path, data) AndAlso (((data.Attributes And DirectoryFlag) <> 0) = folder)
        End Function

        ' Advisory lookup only for destination hints and inventory. Publication and reuse
        ' must propagate access errors, especially when checking incomplete markers.
        Public Shared Function CanFind(path As System.String) As System.Boolean
            Try
                Return Exists(path)
            Catch ex As System.IO.IOException
                System.Diagnostics.Trace.TraceWarning("Cannot check conversion path: " & path & " " & ex.Message)
                Return False
            End Try
        End Function

        Public Shared Function Stamp(path As System.String) As (Length As System.Int64, LastWriteTimeUtc As System.DateTime)
            If path.Length < 240 Then
                Dim info As New System.IO.FileInfo(path)
                Return (info.Length, info.LastWriteTimeUtc)
            End If
            Dim data As New FileData()
            If Not Probe(path, data) OrElse (data.Attributes And DirectoryFlag) <> 0 Then Throw New System.IO.FileNotFoundException("Source file no longer available.", path)
            Return ((CLng(data.SizeHigh) << 32) Or CLng(data.SizeLow),
                    System.DateTime.FromFileTimeUtc((CLng(data.WrittenHigh) << 32) Or CLng(data.WrittenLow)))
        End Function

        Public Shared Function Inventory(root As System.String, search As System.IO.SearchOption,
                skippedLinks As System.Collections.Generic.List(Of System.String)) As System.String()
            Try
                If root.Length < 240 Then Return System.IO.Directory.GetFiles(root, "*.*", search)
            Catch ex As System.IO.IOException When TypeOf ex Is System.IO.PathTooLongException OrElse (ex.HResult And &HFFFF) = 206
                ' Restart the complete inventory. Never return a partially enumerated queue.
            End Try
            Return InventoryNative(root, search, skippedLinks, System.Threading.CancellationToken.None, False)
        End Function

        ' The native walk avoids the managed recursive search following directory
        ' junctions before it hits a long path. Keep the original conversion entry point.
        Public Shared Function InventoryWithoutLinks(root As System.String, search As System.IO.SearchOption,
                skippedLinks As System.Collections.Generic.List(Of System.String),
                token As System.Threading.CancellationToken) As System.String()
            Return InventoryNative(root, search, skippedLinks, token, True)
        End Function

        Private Shared Function InventoryNative(root As System.String, search As System.IO.SearchOption,
                skippedLinks As System.Collections.Generic.List(Of System.String),
                token As System.Threading.CancellationToken, skipFileLinks As System.Boolean) As System.String()
            Dim folders As New System.Collections.Generic.Queue(Of System.String)()
            Dim files As New System.Collections.Generic.List(Of System.String)()
            folders.Enqueue(root)
            While folders.Count > 0
                token.ThrowIfCancellationRequested()
                Dim directory = folders.Dequeue()
                Dim data As New FindData()
                Dim handle = FindFirstFileW(Extended(directory).TrimEnd("\"c) & "\*", data)
                If handle = New System.IntPtr(-1) Then
                    Dim code = System.Runtime.InteropServices.Marshal.GetLastWin32Error()
                    If code = 2 Then Continue While
                    Dim cause = Failure(code, directory)
                    Throw New System.IO.IOException(directory & " - " & cause.Message, cause)
                End If
                Try
                    Do
                        token.ThrowIfCancellationRequested()
                        If data.Name <> "." AndAlso data.Name <> ".." Then
                            Dim path = System.IO.Path.Combine(directory, data.Name)
                            Dim isFolder = (data.Info.Attributes And DirectoryFlag) <> 0
                            ' Exclude name-surrogate links. Ordinary cloud placeholders can still be read.
                            Dim linked = (data.Info.Attributes And LinkFlag) <> 0 AndAlso (data.Reserved0 And &H20000000UI) <> 0
                            If Not isFolder Then
                                If linked AndAlso skipFileLinks Then
                                    skippedLinks.Add(path)
                                Else
                                    files.Add(path)
                                End If
                            ElseIf search = System.IO.SearchOption.AllDirectories Then
                                If linked Then
                                    skippedLinks.Add(path)
                                Else
                                    folders.Enqueue(path)
                                End If
                            End If
                        End If
                    Loop While FindNextFileW(handle, data)
                    Dim code = System.Runtime.InteropServices.Marshal.GetLastWin32Error()
                    If code <> 18 Then Throw Failure(code, directory)
                Finally
                    FindClose(handle)
                End Try
            End While
            Return files.ToArray()
        End Function

        Public Shared Sub EnsureDirectory(directory As System.String)
            If directory.Length < 240 Then
                System.IO.Directory.CreateDirectory(directory)
                Return
            End If
            Dim pending As New System.Collections.Generic.Stack(Of System.String)()
            While Not Exists(directory, True)
                pending.Push(directory)
                directory = Parent(directory)
                If System.String.IsNullOrEmpty(directory) Then Throw New System.IO.DirectoryNotFoundException()
            End While
            While pending.Count > 0
                Dim path = pending.Pop()
                If Not CreateDirectoryW(Extended(path), System.IntPtr.Zero) Then
                    Dim code = System.Runtime.InteropServices.Marshal.GetLastWin32Error()
                    If code <> 183 OrElse Not Exists(path, True) Then Throw Failure(code, path)
                End If
            End While
        End Sub

        Private Shared Function OpenStream(path As System.String, mode As System.IO.FileMode, access As System.IO.FileAccess,
                sharing As System.IO.FileShare, Optional temporaryLock As System.Boolean = False) As System.IO.FileStream
            If path.Length < 240 Then
                Return New System.IO.FileStream(path, mode, access, sharing, If(temporaryLock, 1, 4096),
                    If(temporaryLock, System.IO.FileOptions.DeleteOnClose, System.IO.FileOptions.None))
            End If
            Dim rights As System.UInt32 = If(access = System.IO.FileAccess.Read, &H80000000UI,
                If(access = System.IO.FileAccess.ReadWrite, &HC0000000UI, &H40000000UI))
            If temporaryLock Then rights = rights Or &H10000UI
            Dim disposition = If(mode = System.IO.FileMode.Append, System.IO.FileMode.OpenOrCreate, mode)
            Dim handle = CreateFileW(Extended(path), rights, CUInt(sharing), System.IntPtr.Zero, CUInt(disposition),
                                     If(temporaryLock, &H4000000UI, &H80UI), System.IntPtr.Zero)
            If handle.IsInvalid Then
                Dim code = System.Runtime.InteropServices.Marshal.GetLastWin32Error()
                handle.Dispose()
                Throw Failure(code, path)
            End If
            Dim stream As System.IO.FileStream = Nothing
            Try
                stream = New System.IO.FileStream(handle, access)
                If mode = System.IO.FileMode.Append Then stream.Seek(0, System.IO.SeekOrigin.End)
                Return stream
            Catch
                If stream IsNot Nothing Then stream.Dispose()
                handle.Dispose()
                Throw
            End Try
        End Function

        ' Resume indexes require both access flags on the same exclusive handle.
        Public Shared Function OpenAnalysisJournal(path As System.String, existing As System.Boolean) As System.IO.FileStream
            If existing Then
                Dim data As FileData
                If Not Probe(path, data) OrElse (data.Attributes And (DirectoryFlag Or LinkFlag)) <> 0 Then
                    Throw New System.IO.IOException("Choose a regular local or network checkpoint file.")
                End If
            End If
            Return OpenStream(path, If(existing, System.IO.FileMode.Open, System.IO.FileMode.CreateNew),
                              System.IO.FileAccess.ReadWrite, System.IO.FileShare.None)
        End Function

        Public Shared Function Guard(path As System.String) As System.IO.FileStream
            Return OpenStream(path, System.IO.FileMode.OpenOrCreate, System.IO.FileAccess.Write, System.IO.FileShare.None, True)
        End Function

        Public Shared Function Reader(path As System.String) As System.IO.StreamReader
            Return Reader(path, System.Text.Encoding.UTF8)
        End Function

        Public Shared Function Reader(path As System.String, encoding As System.Text.Encoding) As System.IO.StreamReader
            If encoding Is Nothing Then Throw New System.ArgumentNullException(NameOf(encoding))
            Return New System.IO.StreamReader(OpenStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read),
                                              encoding, True)
        End Function

        Public Shared Function Writer(path As System.String, mode As System.IO.FileMode,
                Optional bom As System.Boolean = True) As System.IO.StreamWriter
            Return New System.IO.StreamWriter(OpenStream(path, mode, System.IO.FileAccess.Write, System.IO.FileShare.Read),
                                             New System.Text.UTF8Encoding(bom))
        End Function

        Public Shared Sub Delete(path As System.String)
            If path.Length < 240 Then
                System.IO.File.Delete(path)
            ElseIf Not DeleteFileW(Extended(path)) Then
                Dim code = System.Runtime.InteropServices.Marshal.GetLastWin32Error()
                If code <> 2 AndAlso code <> 3 Then Throw Failure(code, path)
            End If
        End Sub

        Public Shared Sub Commit(temporary As System.String, path As System.String)
            Commit(temporary, path, replaceExisting:=True)
        End Sub

        Public Shared Sub Commit(temporary As System.String, path As System.String, replaceExisting As System.Boolean)
            ' Both move operations refuse to replace a destination that appeared in the meantime.
            Dim replacing = replaceExisting AndAlso Exists(path)
            If temporary.Length < 240 AndAlso path.Length < 240 Then
                If replacing Then
                    System.IO.File.Replace(temporary, path, Nothing)
                Else
                    System.IO.File.Move(temporary, path)
                End If
            ElseIf replacing Then
                If Not ReplaceFileW(Extended(path), Extended(temporary), System.IntPtr.Zero, 0UI, System.IntPtr.Zero, System.IntPtr.Zero) Then
                    Throw Failure(System.Runtime.InteropServices.Marshal.GetLastWin32Error(), path)
                End If
            ElseIf Not MoveFileW(Extended(temporary), Extended(path)) Then
                Throw Failure(System.Runtime.InteropServices.Marshal.GetLastWin32Error(), path)
            End If
        End Sub

        Public Shared Function StageInput(source As System.String, token As System.Threading.CancellationToken) As System.String
            Dim scratchRoot = Global.SharedLibrary.Agents.FilePathBudget.TemporaryWorkingRoot("RIr_")
            EnsureDirectory(scratchRoot)
            Dim target = System.IO.Path.Combine(scratchRoot, "RIr_" & System.Guid.NewGuid().ToString("N") & System.IO.Path.GetExtension(source))
            Global.SharedLibrary.Agents.FilePathBudget.RequireGeneratedPath(target, Global.SharedLibrary.Agents.FilePathBudget.ToolWorkingReserve)
            Dim owned As System.Boolean = False
            Try
                Using inputStream = OpenStream(source, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read),
                      outputStream = OpenStream(target, System.IO.FileMode.CreateNew, System.IO.FileAccess.Write, System.IO.FileShare.None)
                    owned = True
                    Dim buffer(81919) As System.Byte
                    Do
                        token.ThrowIfCancellationRequested()
                        Dim count = inputStream.Read(buffer, 0, buffer.Length)
                        If count = 0 Then Exit Do
                        outputStream.Write(buffer, 0, count)
                    Loop
                End Using
                Return target
            Catch
                If owned Then Delete(target)
                Throw
            End Try
        End Function
    End Class
End Namespace
