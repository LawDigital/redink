' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.43 (P18V45 point 91): the update check with REAL packages: download over HTTP on this computer, size, SHA-256, signature,
' publisher. Not part of the normal self-test, because it needs three files:
'   AskInky.SelfTest --signed-update <Ask Inky package signed by VISCHER AG or LawDigital AG> <unsigned package> <package signed by somebody else>
' Nothing is installed: the Windows Installer is never started, only its command is prepared and read. The installation itself is not shown here.
' All files lie in the self-test's own folder; the certificate stores are only read.
Imports AskInky

Partial Module Program
    Private Const Signer As String = "VISCHER AG"

    ' Serves files on 127.0.0.1 as the helper does: askinky/download/<name>.
    Private Function ServeFiles(files As System.Collections.Generic.Dictionary(Of String, String), stopper As System.Threading.CancellationToken) As Integer
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        stopper.Register(Sub() listener.Stop())
        Dim serve As System.Func(Of System.Threading.Tasks.Task) =
            Async Function() As System.Threading.Tasks.Task
                Do While Not stopper.IsCancellationRequested
                    Try
                        Using client As System.Net.Sockets.TcpClient = Await listener.AcceptTcpClientAsync()
                            Dim stream = client.GetStream()
                            Dim buffer(16383) As Byte
                            Dim count As Integer = Await stream.ReadAsync(buffer, 0, buffer.Length)
                            Dim line As String = System.Text.Encoding.ASCII.GetString(buffer, 0, count).Split(vbCr)(0)
                            Dim path As String = Nothing
                            If files.TryGetValue(line.Split(" "c)(1), path) Then
                                Using source = System.IO.File.OpenRead(path)
                                    Dim head = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 200 OK" & vbCrLf & "Content-Length: " & source.Length & vbCrLf & "Connection: close" & vbCrLf & vbCrLf)
                                    Await stream.WriteAsync(head, 0, head.Length)
                                    Await source.CopyToAsync(stream)
                                End Using
                            Else
                                Dim head = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 404 X" & vbCrLf & "Content-Length: 0" & vbCrLf & "Connection: close" & vbCrLf & vbCrLf)
                                Await stream.WriteAsync(head, 0, head.Length)
                            End If
                        End Using
                    Catch ex As System.Exception
                        If stopper.IsCancellationRequested Then Return         ' a client that hung up early is expected (too long file)
                    End Try
                Loop
            End Function
        Dim running As System.Threading.Tasks.Task = System.Threading.Tasks.Task.Run(serve)
        Return DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
    End Function

    Private Function HashOf(path As String) As String
        Using stream = System.IO.File.OpenRead(path)
            Return System.Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(stream)).ToLowerInvariant()
        End Using
    End Function

    ' The installed versions Windows lists as Ask Inky (only read).
    Private Function InstalledAskInky() As String
        Dim found As New System.Collections.Generic.List(Of String)()
        For Each hive In {Microsoft.Win32.Registry.CurrentUser, Microsoft.Win32.Registry.LocalMachine}
            Using list = hive.OpenSubKey("SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall")
                If list Is Nothing Then Continue For
                For Each name In list.GetSubKeyNames()
                    Using entry = list.OpenSubKey(name)
                        Dim title As String = TryCast(entry?.GetValue("DisplayName"), String)
                        If title IsNot Nothing AndAlso title.Contains("Ask Inky") Then found.Add(name & " " & TryCast(entry.GetValue("DisplayVersion"), String))
                    End Using
                Next
            End Using
        Next
        found.Sort(System.StringComparer.Ordinal)
        Return String.Join(";", found)
    End Function

    Private Function SignedUpdateChecks(args As String()) As Integer
        Dim at As Integer = System.Array.IndexOf(args, "--signed-update")
        If args.Length < at + 4 OrElse Not {1, 2, 3}.All(Function(i) System.IO.File.Exists(args(at + i))) Then
            System.Console.WriteLine("FAIL signed update: three existing files are needed (signed, unsigned, other publisher); nothing was checked")
            Return 2
        End If
        Dim work As String = System.IO.Path.Combine(StoragePaths.Root, "signed-update")
        System.IO.Directory.CreateDirectory(work)
        Dim signed As String = System.IO.Path.Combine(work, "signed.bin"), unsigned As String = System.IO.Path.Combine(work, "unsigned.bin")
        Dim other As String = System.IO.Path.Combine(work, "other.bin"), changed As String = System.IO.Path.Combine(work, "changed.bin")
        System.IO.File.Copy(args(at + 1), signed, True)
        System.IO.File.Copy(args(at + 2), unsigned, True)
        System.IO.File.Copy(args(at + 3), other, True)
        System.IO.File.Copy(signed, changed, True)
        For Each copy In {signed, unsigned, other, changed}
            System.IO.File.SetAttributes(copy, System.IO.FileAttributes.Normal)
        Next
        Using stream As New System.IO.FileStream(changed, System.IO.FileMode.Open, System.IO.FileAccess.ReadWrite)
            stream.Position = stream.Length \ 2                             ' one bit in the middle, same size
            Dim value As Integer = stream.ReadByte()
            stream.Position -= 1
            stream.WriteByte(CByte(value Xor 1))
        End Using
        System.Console.WriteLine("signed " & args(at + 1) & " " & HashOf(signed).Substring(0, 12) & " | unsigned " & args(at + 2) & " " & HashOf(unsigned).Substring(0, 12) &
                                 " | other " & args(at + 3) & " " & HashOf(other).Substring(0, 12))
        Dim installedBefore As String = InstalledAskInky()

        ' what Windows itself says about the four files
        Dim otherName As String = AuthenticodeVerifier.TrustedSignerOrganization(other)
        Check("signed update: Windows trusts the signature of the real package, publisher " & Signer, AuthenticodeVerifier.TrustedSignerOrganization(signed) = Signer)
        Check("signed update: the package of another publisher is validly signed too (" & otherName & "), so only the publisher rule can refuse it", otherName.Length > 0 AndAlso otherName <> Signer AndAlso otherName <> "LawDigital AG")
        Check("signed update: no signature -> no publisher", AuthenticodeVerifier.TrustedSignerOrganization(unsigned) = "")
        Check("signed update: one changed bit -> no publisher", AuthenticodeVerifier.TrustedSignerOrganization(changed) = "")

        Using stopper As New System.Threading.CancellationTokenSource()
            Const Name As String = "AskInky-99.0.1-x64.msi"
            Dim files As New System.Collections.Generic.Dictionary(Of String, String)()
            Dim port As Integer = ServeFiles(files, stopper.Token)
            Dim config As New ClientConfig With {.HelperUrl = "http://127.0.0.1:" & port}
            Dim target As String = System.IO.Path.Combine(UpdateWatch.Folder, Name)
            ' the whole way: answer of the helper -> download -> size -> SHA-256 -> signature -> publisher. "" = refused without a reason
            Dim take = Function(file As String, organisation As String, hash As String, size As Long) As String
                           files("/askinky/download/" & Name) = file
                           If System.IO.File.Exists(target) Then System.IO.File.Delete(target)
                           Dim answer As String = System.Text.Json.JsonSerializer.Serialize(New System.Collections.Generic.Dictionary(Of String, Object) From {
                               {"version", "99.0.1"}, {"file", Name}, {"sha256", hash}, {"size", size}, {"signerOrganization", organisation}})
                           Dim info As ClientUpdateInfo
                           Using doc = System.Text.Json.JsonDocument.Parse(answer)
                               info = HelperModern.ParseUpdate(doc.RootElement)
                           End Using
                           If info Is Nothing Then Return "answer not understood"
                           Try
                               Return "OK " & HelperModern.DownloadUpdateAsync(config, info, System.Threading.CancellationToken.None).GetAwaiter().GetResult()
                           Catch ex As HelperFailure
                               Return ex.ResourceKey
                           End Try
                       End Function
            Dim nothingLeft = Function() Not System.IO.File.Exists(target) AndAlso Not System.IO.File.Exists(target & ".part")
            Dim length = Function(file As String) New System.IO.FileInfo(file).Length

            Dim result As String = take(signed, Signer, HashOf(signed), length(signed))
            Check("signed update: the real signed package is taken, unchanged, in the updates folder (" & result & ")", result = "OK " & target AndAlso HashOf(target) = HashOf(signed) AndAlso Not System.IO.File.Exists(target & ".part"))
            ' only prepared and read, never started
            Dim command = UpdateWatch.InstallerCommand(target)
            Dim wanted As String = String.Join("|", {"/i", target, "/quiet", "/norestart", "/l*", target & ".install.log", "AUTOSTARTAFTERINSTALL=1"})
            Check("signed update: the installer would get exactly this file, without a window and without a restart of Windows", UpdateWatch.IsOwnPackage(target) AndAlso command.FileName = "msiexec.exe" AndAlso Not command.UseShellExecute AndAlso String.Join("|", command.ArgumentList) = wanted)
            result = take(signed, "", HashOf(signed), length(signed))
            Check("signed update: taken also when the helper names no publisher (" & result & ")", result = "OK " & target)
            result = take(signed, "LawDigital AG", HashOf(signed), length(signed))
            Check("signed update: the helper names another publisher than the file -> refused, nothing left (" & result & ")", result = "desktop.updateUnsigned" AndAlso nothingLeft())
            result = take(unsigned, Signer, HashOf(unsigned), length(unsigned))
            Check("signed update: unsigned package with the right SHA-256 -> refused, nothing left (" & result & ")", result = "desktop.updateUnsigned" AndAlso nothingLeft())
            result = take(changed, Signer, HashOf(changed), length(changed))
            Check("signed update: changed package with the right SHA-256 -> refused, nothing left (" & result & ")", result = "desktop.updateUnsigned" AndAlso nothingLeft())
            result = take(changed, Signer, HashOf(signed), length(signed))
            Check("signed update: changed on the way -> refused, nothing left (" & result & ")", result = "desktop.updateInvalid" AndAlso nothingLeft())
            For Each claimed In {otherName, Signer, ""}
                result = take(other, claimed, HashOf(other), length(other))
                Check("signed update: another publisher, helper says '" & claimed & "' -> refused, nothing left (" & result & ")", result = "desktop.updateUnsigned" AndAlso nothingLeft())
            Next
            result = take(signed, Signer, HashOf(signed), length(signed) - 1)
            Check("signed update: longer than announced -> refused, no package left (" & result & ")", result = "desktop.updateInvalid" AndAlso Not System.IO.File.Exists(target))
            stopper.Cancel()
        End Using

        Check("signed update: the installed Ask Inky is untouched (" & installedBefore & ")", InstalledAskInky() = installedBefore)
        System.Console.WriteLine($"{passed} passed, {failed} failed")
        Return If(failed = 0, 0, 1)
    End Function
End Module
