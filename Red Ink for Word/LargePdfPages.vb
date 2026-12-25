' Part of "Red Ink" (Word and Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: LargePdfPages.vb
' Purpose: Read physical page numbers, bookmarks and copy approved PDF ranges.
' Architecture: Use PdfPig on seekable file streams. Bound intermediate files
' while writing. Open a fresh reader per range so caches cannot accumulate over
' the entire job. The caller owns the source lease, plan, receipts and publication.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Friend NotInheritable Class LargePdfPages
    Private ReadOnly trace As System.Action(Of System.String)

    Friend Sub New(writeLog As System.Action(Of System.String))
        trace = writeLog
    End Sub

    Private Shared Function OpenReader(path As System.String) As System.IO.FileStream
        Return New System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read,
                                        System.IO.FileShare.Read, 65536, System.IO.FileOptions.RandomAccess)
    End Function

    Friend Function CountAsync(path As System.String, token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Int32)
        Return System.Threading.Tasks.Task.Run(
            Function()
                Using stream = OpenReader(path), pdf = UglyToad.PdfPig.PdfDocument.Open(stream)
                    token.ThrowIfCancellationRequested()
                    If pdf.NumberOfPages < 1 Then Throw New System.IO.InvalidDataException("The PDF contains no pages.")
                    Return pdf.NumberOfPages
                End Using
            End Function, token)
    End Function

    Friend Function BookmarksAsync(path As System.String, count As System.Int32, cleanTitle As System.Func(Of System.String, System.String),
            token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Collections.Generic.SortedDictionary(Of System.Int32, System.String))
        Return System.Threading.Tasks.Task.Run(
            Function() As System.Collections.Generic.SortedDictionary(Of System.Int32, System.String)
                Using stream = OpenReader(path), pdf = UglyToad.PdfPig.PdfDocument.Open(stream)
                    Dim outline As UglyToad.PdfPig.Outline.Bookmarks = Nothing
                    If Not pdf.TryGetBookmarks(outline, allowContainerNode:=True) OrElse outline Is Nothing Then Return Nothing
                    Dim nodes = outline.Roots
                    ' Unwrap a single document parent. Never use a remote document's page number.
                    While nodes.Count = 1
                        token.ThrowIfCancellationRequested()
                        Dim parent = nodes(0)
                        If parent.GetType() Is GetType(UglyToad.PdfPig.Outline.DocumentBookmarkNode) Then
                            If DirectCast(parent, UglyToad.PdfPig.Outline.DocumentBookmarkNode).PageNumber <> 1 Then Exit While
                        ElseIf Not TypeOf parent Is UglyToad.PdfPig.Outline.ContainerBookmarkNode Then
                            Return Nothing
                        End If
                        nodes = parent.Children
                    End While
                    Dim starts As New System.Collections.Generic.SortedDictionary(Of System.Int32, System.String) From {{1, ""}}
                    Dim previous As System.Int32 = 0
                    Dim chars As System.Int64 = 0
                    For Each node In nodes
                        token.ThrowIfCancellationRequested()
                        If node.GetType() IsNot GetType(UglyToad.PdfPig.Outline.DocumentBookmarkNode) Then Return Nothing
                        Dim page = DirectCast(node, UglyToad.PdfPig.Outline.DocumentBookmarkNode).PageNumber
                        If page <= previous OrElse page > count Then Return Nothing
                        chars += If(node.Title, "").Length
                        If chars > 4194304 Then Throw New System.IO.InvalidDataException("PDF bookmark metadata exceeds the review limit.")
                        starts(page) = cleanTitle(node.Title)
                        previous = page
                    Next
                    Return If(starts.Count > 1, starts, Nothing)
                End Using
            End Function, token)
    End Function

    Friend Function VerifyPagesAsync(path As System.String, expected As System.Int32,
            token As System.Threading.CancellationToken) As System.Threading.Tasks.Task
        Return System.Threading.Tasks.Task.Run(
            Sub()
                Using stream = OpenReader(path), pdf = UglyToad.PdfPig.PdfDocument.Open(stream, UglyToad.PdfPig.ParsingOptions.LenientParsingOff)
                    If expected < 1 OrElse pdf.NumberOfPages <> expected Then
                        Throw New System.IO.InvalidDataException("The verified exhibit page count differs from the approved range.")
                    End If
                    CheckStoredPages(pdf, expected, token)
                    For number As System.Int32 = 1 To expected
                        token.ThrowIfCancellationRequested()
                        Dim page = pdf.GetPage(number)
                        If page.Number <> number OrElse Not (page.Width > 0 AndAlso page.Height > 0) Then
                            Throw New System.IO.InvalidDataException($"Cannot verify page {number} of the new exhibit.")
                        End If
                    Next
                    token.ThrowIfCancellationRequested()
                End Using
            End Sub, token)
    End Function

    Friend Function CopyPagesAsync(source As System.String, first As System.Int32, last As System.Int32, target As System.String,
            token As System.Threading.CancellationToken, Optional byteLimit As System.Int64 = 0) As System.Threading.Tasks.Task(Of System.Boolean)
        Return System.Threading.Tasks.Task.Run(Function() CopyRange(source, first, last, target, token, byteLimit), token)
    End Function

    Private Function CopyRange(source As System.String, first As System.Int32, last As System.Int32, target As System.String,
            token As System.Threading.CancellationToken, byteLimit As System.Int64) As System.Boolean
        If first < 1 OrElse last < first OrElse byteLimit < 0 Then Throw New System.ArgumentOutOfRangeException(NameOf(first))
        Dim created As System.Boolean = False
        Dim complete As System.Boolean = False
        Try
            Using input = OpenReader(source), pdf = UglyToad.PdfPig.PdfDocument.Open(input)
                If last > pdf.NumberOfPages Then Throw New System.IO.InvalidDataException("The page range extends beyond the source PDF.")
                token.ThrowIfCancellationRequested()
                Dim pageInfo As New RangePageFactory(pdf)
                pdf.AddPageFactory(Of System.Int32)(pageInfo)
                Using output As New RangeStream(target, token, byteLimit)
                    created = True
                    ' The stream constructor finalizes the page tree and cross-reference on Dispose.
                    ' Calling Build would materialize the entire exhibit as a second byte array.
                    Using writer As New UglyToad.PdfPig.Writer.PdfDocumentBuilder(output, disposeStream:=False,
                            version:=System.Math.Max(1.7, pdf.Version))
                        Dim options As New UglyToad.PdfPig.Writer.PdfDocumentBuilder.AddPageOptions With {
                            .KeepAnnotations = True,
                            .CopyLinkFunc = AddressOf pageInfo.SelectLink
                        }
                        For number As System.Int32 = first To last
                            token.ThrowIfCancellationRequested()
                            Dim rotation = pdf.GetPage(Of System.Int32)(number)
                            Dim copied = writer.AddPage(pdf, number, options)
                            copied.SetRotation(New UglyToad.PdfPig.Content.PageRotationDegrees(rotation))
                            pageInfo.CopyLocalLinks(copied, number, first, last)
                        Next
                        If writer.Pages.Count <> last - first + 1 Then Throw New System.IO.InvalidDataException("Incomplete PDF page range.")
                    End Using
                    output.Flush()
                    If output.Length = 0 Then Throw New System.IO.InvalidDataException("The PDF writer returned an empty file.")
                End Using
                If pageInfo.HasAnnotations Then
                    Using staged = OpenReader(target), check = UglyToad.PdfPig.PdfDocument.Open(staged, UglyToad.PdfPig.ParsingOptions.LenientParsingOff)
                        CheckStoredPages(check, last - first + 1, token)
                    End Using
                End If
            End Using
            token.ThrowIfCancellationRequested()
            complete = True
            Return True
        Catch ex As RangeLimitException
            token.ThrowIfCancellationRequested()
            Return False
        Finally
            If created AndAlso Not complete Then
                Try
                    System.IO.File.Delete(target)
                Catch cleanup As System.Exception
                    trace("range_cleanup_failed type=" & cleanup.GetType().Name)
                End Try
            End If
        End Try
    End Function

    ' Read inherited page-tree attributes without decoding fonts or raster content.
    ' Work only in this range reader's cache. The original file stays read-only.
    Private NotInheritable Class RangePageFactory
        Implements UglyToad.PdfPig.Content.IPageFactory(Of System.Int32)

        Private ReadOnly source As UglyToad.PdfPig.PdfDocument
        Friend HasAnnotations As System.Boolean

        Friend Sub New(document As UglyToad.PdfPig.PdfDocument)
            source = document
        End Sub

        Private Function Resolve(value As UglyToad.PdfPig.Tokens.IToken) As UglyToad.PdfPig.Tokens.IToken
            Dim reference = TryCast(value, UglyToad.PdfPig.Tokens.IndirectReferenceToken)
            If reference Is Nothing Then Return value
            Return source.Structure.GetObject(reference.Data).Data
        End Function

        Public Function Create(number As System.Int32, page As UglyToad.PdfPig.Tokens.DictionaryToken,
                members As UglyToad.PdfPig.Content.PageTreeMembers, names As UglyToad.PdfPig.Outline.Destinations.NamedDestinations
                ) As System.Int32 Implements UglyToad.PdfPig.Content.IPageFactory(Of System.Int32).Create
            Dim raw As UglyToad.PdfPig.Tokens.IToken = Nothing
            If page.TryGet(UglyToad.PdfPig.Tokens.NameToken.Annots, raw) Then
                Dim annotations = TryCast(Resolve(raw), UglyToad.PdfPig.Tokens.ArrayToken)
                If annotations IsNot Nothing Then
                    HasAnnotations = True
                    For Each entry In annotations.Data
                        Dim item = TryCast(Resolve(entry), UglyToad.PdfPig.Tokens.DictionaryToken)
                        If item IsNot Nothing Then DetachFieldTree(item)
                    Next
                End If
            End If
            Return members.Rotation
        End Function

        ' An annotation's parent may point back to widgets on other pages via Kids.
        ' Keep inherited field properties and the local appearance, but never follow
        ' those siblings or their page references into a different exhibit.
        Private Sub DetachFieldTree(item As UglyToad.PdfPig.Tokens.DictionaryToken)
            Dim raw As UglyToad.PdfPig.Tokens.IToken = Nothing
            Dim visited As New System.Collections.Generic.HashSet(Of UglyToad.PdfPig.Core.IndirectReference)()
            While item.TryGet(UglyToad.PdfPig.Tokens.NameToken.Parent, raw)
                Dim reference = TryCast(raw, UglyToad.PdfPig.Tokens.IndirectReferenceToken)
                If reference Is Nothing OrElse Not visited.Add(reference.Data) Then
                    Throw New System.IO.InvalidDataException("Cannot safely separate the PDF annotation hierarchy.")
                End If
                item = TryCast(Resolve(reference), UglyToad.PdfPig.Tokens.DictionaryToken)
                If item Is Nothing Then Throw New System.IO.InvalidDataException("Missing PDF annotation parent.")
                source.Structure.TokenScanner.ReplaceToken(reference.Data, item.Without("Kids").Without("P"))
            End While
        End Sub
        ' Copying a GoTo dictionary would also copy the old target page and its entire tree.
        ' Rebuild only links inside this range using the new physical page numbers.
        Private hasLocalLinks As System.Boolean

        Friend Function SelectLink(action As UglyToad.PdfPig.Actions.PdfAction) As UglyToad.PdfPig.Actions.PdfAction
            If action IsNot Nothing AndAlso action.GetType() Is GetType(UglyToad.PdfPig.Actions.GoToAction) Then
                hasLocalLinks = True
                Return Nothing
            End If
            Return action
        End Function

        Friend Sub CopyLocalLinks(copied As UglyToad.PdfPig.Writer.PdfPageBuilder, number As System.Int32,
                                  first As System.Int32, last As System.Int32)
            If Not hasLocalLinks Then Return
            hasLocalLinks = False
            For Each annotation In source.GetPage(number).GetAnnotations()
                If annotation.Type <> UglyToad.PdfPig.Annotations.AnnotationType.Link OrElse annotation.Action Is Nothing OrElse
                        annotation.Action.GetType() IsNot GetType(UglyToad.PdfPig.Actions.GoToAction) Then Continue For
                Dim target = DirectCast(annotation.Action, UglyToad.PdfPig.Actions.GoToAction).Destination
                If target.PageNumber < first OrElse target.PageNumber > last Then Continue For
                Dim destination As New UglyToad.PdfPig.Outline.Destinations.ExplicitDestination(
                    target.PageNumber - first + 1, target.Type, target.Coordinates)
                ' The public display rectangle already includes rotation. Use the raw page coordinates.
                Dim raw = DirectCast(Resolve(annotation.AnnotationDictionary.Data("Rect")), UglyToad.PdfPig.Tokens.ArrayToken)
                Dim bounds = UglyToad.PdfPig.Util.ArrayTokenExtensions.ToRectangle(raw, source.Structure.TokenScanner)
                copied.AddLink(New UglyToad.PdfPig.Writer.LinkAnnotation(New UglyToad.PdfPig.Actions.GoToAction(destination),
                    bounds, annotation.Border, Nothing, Nothing, annotation.QuadPoints))
            Next
        End Sub
    End Class

    ' Count stored page objects too. A second, unreachable page tree must never
    ' be sent for OCR or published as part of a verified exhibit.
    Private Shared Sub CheckStoredPages(pdf As UglyToad.PdfPig.PdfDocument, expected As System.Int32,
                                        token As System.Threading.CancellationToken)
        Dim stored As System.Int32 = 0
        For Each reference In pdf.Structure.CrossReferenceTable.ObjectOffsets.Keys
            token.ThrowIfCancellationRequested()
            If reference.ObjectNumber = 0 Then Continue For
            Dim item = TryCast(pdf.Structure.GetObject(reference).Data, UglyToad.PdfPig.Tokens.DictionaryToken)
            Dim kind As UglyToad.PdfPig.Tokens.NameToken = Nothing
            If item IsNot Nothing AndAlso item.TryGet(Of UglyToad.PdfPig.Tokens.NameToken)(UglyToad.PdfPig.Tokens.NameToken.Type, kind) AndAlso
                    kind.Equals(UglyToad.PdfPig.Tokens.NameToken.Page) Then stored += 1
        Next
        If stored <> expected OrElse pdf.NumberOfPages <> expected Then
            Throw New System.IO.InvalidDataException("The PDF contains unexpected page objects. No exhibit was released.")
        End If
    End Sub

    Private NotInheritable Class RangeLimitException
        Inherits System.IO.IOException
    End Class

    Private NotInheritable Class RangeStream
        Inherits System.IO.FileStream

        Private ReadOnly cancellation As System.Threading.CancellationToken
        Private ReadOnly limit As System.Int64

        Friend Sub New(path As System.String, token As System.Threading.CancellationToken, byteLimit As System.Int64)
            MyBase.New(path, System.IO.FileMode.CreateNew, System.IO.FileAccess.ReadWrite, System.IO.FileShare.None, 65536)
            cancellation = token
            limit = byteLimit
        End Sub

        Private Sub CheckWrite(count As System.Int32)
            cancellation.ThrowIfCancellationRequested()
            If limit > 0 AndAlso Position > limit - count Then Throw New RangeLimitException()
        End Sub

        Public Overrides Sub Write(buffer As System.Byte(), offset As System.Int32, count As System.Int32)
            CheckWrite(count)
            MyBase.Write(buffer, offset, count)
        End Sub

        Public Overrides Sub WriteByte(value As System.Byte)
            CheckWrite(1)
            MyBase.WriteByte(value)
        End Sub
    End Class
End Class

