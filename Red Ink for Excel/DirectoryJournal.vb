' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: DirectoryJournal.vb
' Purpose: Store validated per-document outcomes next to the selected text tree.
' Architecture: An exclusive append stream, protected records and an offset index.
'   Version 2 binds the checkpoint to the report rather than a particular model.
'   Each successful record carries its model. Convert verified v1 files by copy.
'   Never persist request text, credentials or API replies. The model never reads this file.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Imports Profile = Red_Ink_for_Excel.DirectoryAnalysisProfile
Imports SourceIO = SharedLibrary.SharedLibrary.ConversionFiles

Friend NotInheritable Class DirectoryJournal
    Implements System.IDisposable

    Friend NotInheritable Class Result
        Public Property Identity As System.String
        Public Property Origin As System.String
        Public Property Hit As System.Boolean
        Public Property Fields As System.String()
        Public Property Tags As System.String()
        Public Property Recovered As System.Boolean
        Public Property SectionNotes As System.String()
    End Class

    Private Const MaxRecord As System.Int32 = 67108864
    Private ReadOnly offsets As New System.Collections.Generic.Dictionary(Of System.String, System.Int64)(System.StringComparer.Ordinal)
    Private ReadOnly stream As System.IO.FileStream
    Private ReadOnly entropy As System.Byte()
    Private ReadOnly profileDefinition As Profile
    Private ReadOnly originLabel As System.String
    Public ReadOnly FileName As System.String
    Public ReadOnly Resuming As System.Boolean
    Public Property InterruptedTail As System.Boolean

    Public Shared Function Digest(value As System.String) As System.String
        Using algorithm = System.Security.Cryptography.SHA256.Create()
            Return System.BitConverter.ToString(algorithm.ComputeHash(System.Text.Encoding.UTF8.GetBytes(value))).Replace("-", "")
        End Using
    End Function

    Public Shared Function Identity(relative As System.String, text As System.String) As System.String
        Return Digest(relative & vbNullChar & Digest(text))
    End Function

    Public Shared Function Prefix(configuration As System.String, Optional legacy As System.Boolean = False) As System.String
        Using account = System.Security.Principal.WindowsIdentity.GetCurrent()
            Dim version = If(legacy, "report-v1", "report-v2")
            Return "AnalyzeTXT-" & Digest(version & vbNullChar & account.User.Value & vbNullChar & configuration).Substring(0, 32) & "-"
        End Using
    End Function

    ' Prefer a complete v2 generation over any previous model-bound history.
    ' Only prefixes computed from the exact v1 configuration qualify for import.
    Public Shared Function Latest(folder As System.String, namePrefix As System.String,
            legacyKeys As System.Collections.Generic.Dictionary(Of System.String, System.String),
            token As System.Threading.CancellationToken) As System.String
        Dim latestPath As System.String = Nothing
        Dim previous As System.String = Nothing
        Dim ignored As New System.Collections.Generic.List(Of System.String)()
        For Each path In SourceIO.InventoryWithoutLinks(folder, System.IO.SearchOption.TopDirectoryOnly, ignored, token)
            token.ThrowIfCancellationRequested()
            Dim leaf = System.IO.Path.GetFileName(path)
            If leaf.Length <> namePrefix.Length + 25 OrElse Not leaf.EndsWith(".rirun", System.StringComparison.Ordinal) Then Continue For
            Dim key = leaf.Substring(0, namePrefix.Length)
            If key <> namePrefix AndAlso Not legacyKeys.ContainsKey(key) Then Continue For
            If Not System.Text.RegularExpressions.Regex.IsMatch(leaf.Substring(key.Length), "\A[0-9]{19}\.rirun\z") Then Continue For
            If SourceIO.Stamp(path).Length = 0 Then Continue For
            If key = namePrefix Then
                If System.String.CompareOrdinal(path, latestPath) > 0 Then latestPath = path
            ElseIf previous Is Nothing OrElse System.String.CompareOrdinal(leaf.Substring(key.Length),
                    System.IO.Path.GetFileName(previous).Substring(key.Length)) > 0 Then
                previous = path
            End If
        Next
        Return If(latestPath, previous)
    End Function

    Public Sub New(folder As System.String, namePrefix As System.String, previous As System.String, definition As Profile,
            modelLabel As System.String, Optional staging As System.String = Nothing)
        originLabel = modelLabel
        profileDefinition = definition
        Resuming = previous IsNot Nothing
        Dim path = If(previous, System.IO.Path.Combine(folder, namePrefix &
                      System.DateTime.UtcNow.Ticks.ToString("D19", System.Globalization.CultureInfo.InvariantCulture) & ".rirun"))
        FileName = System.IO.Path.GetFileName(path)
        entropy = System.Text.Encoding.UTF8.GetBytes(FileName)
        stream = SourceIO.OpenAnalysisJournal(If(staging, path), Resuming)
    End Sub

    ' Keep the current file and its DPAPI entropy untouched. The copy uses the
    ' final new filename as entropy from the start. Publish only a verified prefix.
    Public Shared Function Upgrade(folder As System.String, prefixV2 As System.String, previous As System.String,
            definition As Profile, oldModel As System.String, token As System.Threading.CancellationToken) As (NewPath As System.String, Interrupted As System.Boolean)
        Dim staging = System.IO.Path.Combine(folder, System.Guid.NewGuid().ToString("N") & ".tmp")
        Dim destination As System.String = Nothing
        Dim partialTail As System.Boolean = False
        Dim created As System.Boolean = False
        Try
            Using source As New DirectoryJournal(folder, prefixV2, previous, definition, oldModel)
                Using output As New DirectoryJournal(folder, prefixV2, Nothing, definition, oldModel, staging)
                    created = True
                    destination = System.IO.Path.Combine(folder, output.FileName)
                    source.LoadIndex(Function() token.IsCancellationRequested, output)
                    partialTail = source.InterruptedTail
                    token.ThrowIfCancellationRequested()
                    output.Commit()
                End Using
                token.ThrowIfCancellationRequested()
                SourceIO.Commit(staging, destination, False)
                created = False
            End Using
            Return (destination, partialTail)
        Finally
            If created Then SourceIO.Delete(staging)
        End Try
    End Function

    ' Only a final incomplete write is recoverable. Do not silently skip damaged
    ' complete records, or treat a decryption error as a negative or a new request.
    Public Sub LoadIndex(cancelled As System.Func(Of System.Boolean), Optional upgradeTarget As DirectoryJournal = Nothing)
        If Not Resuming Then Return
        Dim validEnd As System.Int64 = 0
        While stream.Position < stream.Length
            If cancelled() Then Return
            Dim start = stream.Position
            Dim record = ReadNext(True, upgradeTarget IsNot Nothing)
            If record Is Nothing Then
                InterruptedTail = True
                Exit While
            End If
            offsets.Add(record.Identity, start)
            If upgradeTarget IsNot Nothing Then
                record.Origin = originLabel
                upgradeTarget.AppendRecord(record)
            End If
            validEnd = stream.Position
            If offsets.Count Mod 100 = 0 Then
                Global.SharedLibrary.SharedLibrary.ProgressBarModule.GlobalProgressLabel = $"Analyze TXT · Checking {offsets.Count:N0} saved results"
            End If
        End While
        If InterruptedTail Then
            If validEnd = 0 Then Throw New System.IO.InvalidDataException("No complete checkpoint record. Keep the file and choose New run.")
            If upgradeTarget IsNot Nothing Then Return
            ' Every preceding record passed DPAPI and schema checks. Drop only the incomplete suffix.
            stream.SetLength(validEnd)
            stream.Flush(True)
        End If
    End Sub

    Private Function ReadNext(allowTail As System.Boolean, Optional legacy As System.Boolean = False) As Result
        Using input As New System.IO.BinaryReader(stream, System.Text.Encoding.UTF8, True)
            If allowTail AndAlso stream.Length - stream.Position < 8 Then Return Nothing
            Dim size = input.ReadInt32()
            If size < 1 OrElse size > MaxRecord OrElse input.ReadInt32() <> (Not size) Then
                Throw New System.IO.InvalidDataException("Invalid Analyze TXT checkpoint frame.")
            End If
            If allowTail AndAlso stream.Length - stream.Position < size Then Return Nothing
            Dim buffer = input.ReadBytes(size)
            If buffer.Length <> size Then Throw New System.IO.EndOfStreamException()
            Dim payload = System.Security.Cryptography.ProtectedData.Unprotect(buffer, entropy, System.Security.Cryptography.DataProtectionScope.CurrentUser)
            Dim settings As New Newtonsoft.Json.JsonSerializerSettings With {
                .TypeNameHandling = Newtonsoft.Json.TypeNameHandling.None, .DateParseHandling = Newtonsoft.Json.DateParseHandling.None,
                .MaxDepth = 8, .MissingMemberHandling = Newtonsoft.Json.MissingMemberHandling.Error}
            Dim item = Newtonsoft.Json.JsonConvert.DeserializeObject(Of Result)(System.Text.Encoding.UTF8.GetString(payload), settings)
            If item Is Nothing OrElse item.Identity Is Nothing OrElse item.Identity.Length <> 64 OrElse
                    (legacy AndAlso item.Origin IsNot Nothing) OrElse
                    (Not legacy AndAlso System.String.IsNullOrWhiteSpace(item.Origin)) OrElse
                    item.Hit <> (item.Fields IsNot Nothing) OrElse (item.Hit AndAlso
                    (item.Fields.Length <> profileDefinition.Columns.Length OrElse item.Tags Is Nothing)) Then
                Throw New System.IO.InvalidDataException("Checkpoint does not match the report.")
            End If
            Return item
        End Using
    End Function

    Public Function TryRestore(key As System.String, ByRef position As System.Int64, ByRef record As Result) As System.Boolean
        If Not offsets.TryGetValue(key, position) Then Return False
        record = ReadAt(position)
        If record.Identity <> key Then Throw New System.IO.InvalidDataException("Checkpoint identity mismatch.")
        Return True
    End Function

    Public Function ReadAt(position As System.Int64) As Result
        stream.Position = position
        Return ReadNext(False)
    End Function

    Public Function Save(key As System.String, outcome As Profile.Outcome, sectionNotes As System.String()) As System.Int64
        If outcome.Problem IsNot Nothing Then Throw New System.InvalidOperationException("Cannot checkpoint a failed result.")
        Dim item As New Result With {.Identity = key, .Origin = originLabel, .Recovered = outcome.Recovered, .Hit = outcome.Match IsNot Nothing, .SectionNotes = sectionNotes}
        If item.Hit Then
            Dim cells = outcome.Match.Cells
            Dim fields(cells.Length - 1) As System.String
            For i As System.Int32 = 0 To cells.Length - 1
                If i = profileDefinition.FileIndex OrElse cells(i) Is Nothing Then Continue For
                fields(i) = If(TypeOf cells(i) Is System.DateTime,
                    DirectCast(cells(i), System.DateTime).ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture), DirectCast(cells(i), System.String))
            Next
            item.Fields = fields
            item.Tags = outcome.Match.Tags
        End If
        Return AppendRecord(item)
    End Function

    Private Function AppendRecord(item As Result) As System.Int64
        Dim payload = System.Text.Encoding.UTF8.GetBytes(Newtonsoft.Json.JsonConvert.SerializeObject(item))
        Dim buffer = System.Security.Cryptography.ProtectedData.Protect(payload, entropy, System.Security.Cryptography.DataProtectionScope.CurrentUser)
        If buffer.Length > MaxRecord Then Throw New System.IO.InvalidDataException("The checkpoint record exceeds 64 MiB.")
        Dim position = stream.Seek(0, System.IO.SeekOrigin.End)
        Using output As New System.IO.BinaryWriter(stream, System.Text.Encoding.UTF8, True)
            output.Write(buffer.Length)
            output.Write(Not buffer.Length)
            output.Write(buffer)
        End Using
        Return position
    End Function

    Public Sub Commit()
        stream.Flush(True)
    End Sub

    Public Sub Dispose() Implements System.IDisposable.Dispose
        stream.Dispose()
    End Sub
End Class
