' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: UiaCom.vb
' Purpose: The few UI Automation calls of Ask Inky over the COM interface of Windows.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' 2.1.27 W1040 (BUG-18406): the managed layer (System.Windows.Automation) reads text through the old flat function
' TextRange_GetText of UIAutomationCore.dll. That function ends the process with an access violation as soon as the text
' comes from a real provider in another program (Word, a web page), with .NET 8 and 10 alike and also when called
' directly. The COM interface IUIAutomation of the same Windows component returns the text.
' Interface order = UIAutomationClient.h; the Slot members only keep the places of methods that are not used here.
Friend Module UiaCom
    Friend Const TextPatternId As Integer = 10014
    Friend Const ValuePatternId As Integer = 10002
    Friend Const DocumentControlTypeId As Integer = 50030

    Friend Const GridItemPatternId As Integer = 10007
    Friend Const DataItemControlTypeId As Integer = 50029

    ' "42.1234.7", or "" when the program gives no identity.
    Friend Function IdOf(element As IUiaElement) As String
        If element Is Nothing Then Return ""
        Dim parts As Integer() = element.GetRuntimeId()
        Return IdText(parts, IsHandleOnly(parts) AndAlso element.GetCurrentPattern(TextPatternId) Is Nothing AndAlso element.GetCurrentPattern(ValuePatternId) Is Nothing)
    End Function

    ' 42 (UIA_... native window) + window handle: Windows made this identity itself, the program named no element.
    Friend Function IsHandleOnly(parts As Integer()) As Boolean
        Return parts IsNot Nothing AndAlso parts.Length = 2 AndAlso parts(0) = 42
    End Function

    ' W1040 round 5, R2: a window that is itself a text field (classic edit control) is identified by its handle. Any other
    ' window without elements of its own (remote desktop, own drawing) can hold many fields, so its handle says nothing.
    Friend Function IdText(parts As Integer(), windowWithoutField As Boolean) As String
        If parts Is Nothing OrElse windowWithoutField Then Return ""
        Return String.Join(".", System.Linq.Enumerable.Select(parts, Function(p) p.ToString(System.Globalization.CultureInfo.InvariantCulture)))
    End Function

    ' The element itself or one above it is a document (UIA_DocumentControlTypeId). Structure only, no program names.
    Friend Function InDocument(automation As IUiAutomation, element As IUiaElement) As Boolean
        Dim walker As IUiaTreeWalker = automation.GetControlViewWalker()
        For level As Integer = 0 To 40
            If element Is Nothing Then Return False
            If element.GetCurrentControlType() = DocumentControlTypeId Then Return True
            element = walker.GetParentElement(element)
        Next
        Return False
    End Function

    ' W1040 round 5, R5: the focused element is a cell of a grid (table calculation). Structure only.
    Friend Function IsCell(element As IUiaElement) As Boolean
        Return element.GetCurrentPattern(GridItemPatternId) IsNot Nothing OrElse element.GetCurrentControlType() = DataItemControlTypeId
    End Function

    ' W1040 round 5, R1: fingerprint of up to 100 characters before and after the selection inside the focused text field. "" =
    ' the program does not tell. The same word at another place has other neighbours.
    Friend Function PlaceOf(element As IUiaElement, Optional ByRef atEnd As Boolean = False, Optional ByRef alone As Boolean = False) As String
        Dim pattern As IUiaTextPattern = TryCast(element.GetCurrentPattern(TextPatternId), IUiaTextPattern)
        If pattern Is Nothing Then Return ""
        Dim ranges As IUiaTextRangeArray = pattern.GetSelection()
        If ranges Is Nothing OrElse ranges.GetLength() = 0 Then Return ""
        Dim chosen As IUiaTextRange = ranges.GetElement(0)
        Dim whole As IUiaTextRange = pattern.GetDocumentRange()
        If whole Is Nothing Then Return ""
        Const RangeStart As Integer = 0, RangeEnd As Integer = 1, Character As Integer = 0
        Dim before As IUiaTextRange = chosen.Clone()
        before.MoveEndpointByRange(RangeEnd, chosen, RangeStart)
        before.MoveEndpointByUnit(RangeStart, Character, -100)
        If before.CompareEndpoints(RangeStart, whole, RangeStart) < 0 Then before.MoveEndpointByRange(RangeStart, whole, RangeStart)
        Dim after As IUiaTextRange = chosen.Clone()
        after.MoveEndpointByRange(RangeStart, chosen, RangeEnd)
        after.MoveEndpointByUnit(RangeEnd, Character, 100)
        If after.CompareEndpoints(RangeEnd, whole, RangeEnd) > 0 Then after.MoveEndpointByRange(RangeEnd, whole, RangeEnd)
        Dim following As String = after.GetText(1000)
        atEnd = String.IsNullOrEmpty(following)
        Dim preceding As String = before.GetText(1000)
        alone = ReplaceRule.StandsAlone(preceding, following)
        Return Fingerprint(preceding, following)
    End Function

    ' 2.1.30 (check round 8, E3): number of characters before the selection, "" = the program does not tell. A far position is
    ' told as "far" (always the same way, not depending on time).
    Friend Function PositionOf(element As IUiaElement) As String
        Const RangeStart As Integer = 0, RangeEnd As Integer = 1, Far As Integer = 2000000
        Dim pattern As IUiaTextPattern = TryCast(element.GetCurrentPattern(TextPatternId), IUiaTextPattern)
        If pattern Is Nothing Then Return ""
        Dim ranges As IUiaTextRangeArray = pattern.GetSelection()
        Dim before As IUiaTextRange = pattern.GetDocumentRange()
        If before Is Nothing OrElse ranges Is Nothing OrElse ranges.GetLength() = 0 Then Return ""
        Dim chosen As IUiaTextRange = ranges.GetElement(0)
        before.MoveEndpointByRange(RangeEnd, chosen, RangeStart)
        Dim text As String = before.GetText(Far)
        Dim length As Integer = If(text Is Nothing, 0, text.Length)
        Return If(length >= Far, "far", length.ToString(System.Globalization.CultureInfo.InvariantCulture))
    End Function

    ' 2.1.43 (W1091): does the field itself show its marked text? At the place of the marked text on the screen the field (or a part of it)
    ' must be the element. An editor that keeps a hidden input field with a copy of a few lines fails here: its position is told, but it is the
    ' position in the copy, the same for every identical line. Unknown = False.
    Friend Function ShowsMark(automation As IUiAutomation, element As IUiaElement) As Boolean
        Dim pattern As IUiaTextPattern = TryCast(element.GetCurrentPattern(TextPatternId), IUiaTextPattern)
        If pattern Is Nothing Then Return False
        Dim ranges As IUiaTextRangeArray = pattern.GetSelection()
        If ranges Is Nothing OrElse ranges.GetLength() = 0 Then Return False
        Dim lines As Double() = ranges.GetElement(0).GetBoundingRectangles()      ' left, top, width, height of each visible line
        Dim wanted As String = IdText(element.GetRuntimeId(), False)
        If lines Is Nothing OrElse wanted.Length = 0 Then Return False
        Dim walker As IUiaTreeWalker = automation.GetControlViewWalker()
        For line As Integer = 0 To System.Math.Min(lines.Length \ 4, 5) - 1
            If lines(line * 4 + 2) <= 0 OrElse lines(line * 4 + 3) <= 0 Then Continue For
            Dim there As IUiaElement = automation.ElementFromPoint(New UiaPoint With {
                .X = CInt(lines(line * 4) + lines(line * 4 + 2) / 2), .Y = CInt(lines(line * 4 + 1) + lines(line * 4 + 3) / 2)})
            For level As Integer = 0 To 40
                If there Is Nothing Then Exit For
                If IdText(there.GetRuntimeId(), False) = wanted Then Return True
                there = walker.GetParentElement(there)
            Next
        Next
        Return False
    End Function

    ' 2.1.30: what the target holds after a paste. A cell: its content. Text: up to 2000 characters before the cursor, "" while something
    ' is marked (then nothing was pasted yet).
    Friend Function HeldText(element As IUiaElement) As String
        If IsCell(element) Then
            Dim value As IUiaValuePattern = TryCast(element.GetCurrentPattern(ValuePatternId), IUiaValuePattern)
            Return If(value Is Nothing, "", If(value.GetCurrentValue(), ""))
        End If
        Const RangeStart As Integer = 0, Character As Integer = 0
        Dim pattern As IUiaTextPattern = TryCast(element.GetCurrentPattern(TextPatternId), IUiaTextPattern)
        If pattern Is Nothing Then Return ""
        Dim ranges As IUiaTextRangeArray = pattern.GetSelection()
        Dim whole As IUiaTextRange = pattern.GetDocumentRange()
        If whole Is Nothing OrElse ranges Is Nothing OrElse ranges.GetLength() <> 1 Then Return ""
        Dim before As IUiaTextRange = ranges.GetElement(0).Clone()
        If Not String.IsNullOrEmpty(before.GetText(10)) Then Return ""
        before.MoveEndpointByUnit(RangeStart, Character, -2000)
        If before.CompareEndpoints(RangeStart, whole, RangeStart) < 0 Then before.MoveEndpointByRange(RangeStart, whole, RangeStart)
        Return SelectionService.CleanUiaText(before.GetText(-1))
    End Function

    ' Neighbours, position and length in one text, for UI Automation and the classic edit control alike.
    Friend Function PlaceText(neighbours As String, position As String, length As Integer) As String
        Return neighbours & "/" & position & "/" & length.ToString(System.Globalization.CultureInfo.InvariantCulture)
    End Function

    ' 2.1.29: takes the line breaks at the end out of the selection (Word: the paragraph mark), so that a paste leaves the
    ' paragraph alone. "done" only when the program then shows exactly the rest as selected; otherwise the old selection is set again.
    Friend Function LeaveLastBreaks(element As IUiaElement) As String
        Const RangeEnd As Integer = 1, Character As Integer = 0
        Dim breaks As Char() = {ChrW(13), ChrW(10), ChrW(11)}
        Dim pattern As IUiaTextPattern = TryCast(element.GetCurrentPattern(TextPatternId), IUiaTextPattern)
        If pattern Is Nothing Then Return "no-text"
        Dim ranges As IUiaTextRangeArray = pattern.GetSelection()
        If ranges Is Nothing OrElse ranges.GetLength() <> 1 Then Return "no-range"
        Dim old As IUiaTextRange = ranges.GetElement(0)
        Dim wanted As String = old.GetText(-1).TrimEnd(breaks)
        If wanted.Length = 0 Then Return "only-breaks"
        Dim shorter As IUiaTextRange = old.Clone()
        For i As Integer = 1 To 20
            If shorter.GetText(-1) = wanted OrElse shorter.MoveEndpointByUnit(RangeEnd, Character, -1) = 0 Then Exit For
        Next
        If shorter.GetText(-1) <> wanted Then Return "not-shorter"
        shorter.Select()
        ' 2.1.31: a browser changes the selection a moment after the call has returned.
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Do
            Dim now As IUiaTextRangeArray = pattern.GetSelection()
            If now IsNot Nothing AndAlso now.GetLength() = 1 AndAlso now.GetElement(0).GetText(-1) = wanted Then Return "done"
            System.Threading.Thread.Sleep(30)
        Loop While watch.ElapsedMilliseconds < 800
        old.Select()
        Return "not-shown"
    End Function

    ' The same for a classic edit control, whose whole text and positions are known (screen test of 2.1.28). Pure (self-test).
    Friend Function PlaceIn(text As String, startPos As Integer, endPos As Integer) As String
        Dim first As Integer = System.Math.Max(0, startPos - 100)
        Dim neighbours As String = Fingerprint(text.Substring(first, startPos - first), text.Substring(endPos, System.Math.Min(100, text.Length - endPos)))
        Return PlaceText(neighbours, startPos.ToString(System.Globalization.CultureInfo.InvariantCulture), endPos - startPos)
    End Function

    Private Function Fingerprint(before As String, after As String) As String
        Dim around As String = before & ChrW(0) & after
        Return System.Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(around)))
    End Function

    Friend Function Create() As IUiAutomation
        Return DirectCast(System.Activator.CreateInstance(System.Type.GetTypeFromCLSID(New System.Guid("ff48dba4-60ef-4201-aa87-54103eef594e"), True)), IUiAutomation)
    End Function
End Module

<System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("30cbe57d-d9d0-452a-ab13-7ac5ac4825ee"),
 System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IUiAutomation
    Sub Slot03()
    Sub Slot04()
    Sub Slot05()
    Function ElementFromHandle(window As System.IntPtr) As IUiaElement
    Function ElementFromPoint(point As UiaPoint) As IUiaElement
    Function GetFocusedElement() As IUiaElement
    Sub Slot09()
    Sub Slot10()
    Sub Slot11()
    Sub Slot12()
    Sub Slot13()
    Function GetControlViewWalker() As IUiaTreeWalker
End Interface

<System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("d22108aa-8ac5-49a5-837b-37bbb3d7591e"),
 System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IUiaElement
    Sub Slot03()
    ' 2.1.28 (P44-P001): the identity of the element while it exists (a list of numbers, no content).
    Function GetRuntimeId() As <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.SafeArray, SafeArraySubType:=System.Runtime.InteropServices.VarEnum.VT_I4)> Integer()
    Sub Slot05()
    Sub Slot06()
    Sub Slot07()
    Sub Slot08()
    Sub Slot09()
    Sub Slot10()
    Sub Slot11()
    Sub Slot12()
    Sub Slot13()
    Sub Slot14()
    Sub Slot15()
    Function GetCurrentPattern(patternId As Integer) As <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.IUnknown)> Object
    Sub Slot17()
    Sub Slot18()
    Sub Slot19()
    Function GetCurrentProcessId() As Integer
    Function GetCurrentControlType() As Integer
    Sub Slot22()
    Sub Slot23()
    Sub Slot24()
    Sub Slot25()
    Sub Slot26()
    Sub Slot27()
    Sub Slot28()
    Sub Slot29()
    Sub Slot30()
    Sub Slot31()
    Sub Slot32()
    Sub Slot33()
    Sub Slot34()
    Sub Slot35()
    Sub Slot36()
    Sub Slot37()
    Function GetCurrentIsOffscreen() As Integer
    Sub Slot39()
    Sub Slot40()
    Sub Slot41()
    Sub Slot42()
    Function GetCurrentBoundingRectangle() As UiaRect
End Interface

Friend Structure UiaPoint
    Public X As Integer
    Public Y As Integer
End Structure

Friend Structure UiaRect
    Public Left As Integer
    Public Top As Integer
    Public Right As Integer
    Public Bottom As Integer
End Structure

<System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("4042c624-389c-4afc-a630-9df854a541fc"),
 System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IUiaTreeWalker
    Function GetParentElement(element As IUiaElement) As IUiaElement
    Function GetFirstChildElement(element As IUiaElement) As IUiaElement
    Sub Slot05()
    Function GetNextSiblingElement(element As IUiaElement) As IUiaElement
End Interface

<System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("a94cd8b1-0844-4cd6-9d2d-640537ab39e9"),
 System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IUiaValuePattern
    Sub Slot03()
    Function GetCurrentValue() As <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.BStr)> String
    Function GetCurrentIsReadOnly() As Integer
End Interface

<System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("32eba289-3583-42c9-9c59-3b6d9a1e9b6a"),
 System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IUiaTextPattern
    Sub Slot03()
    Sub Slot04()
    Function GetSelection() As IUiaTextRangeArray
    Sub Slot06()
    Function GetDocumentRange() As IUiaTextRange
End Interface

<System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("ce4ae76a-e717-4c98-81ea-47371d028eb6"),
 System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IUiaTextRangeArray
    Function GetLength() As Integer
    Function GetElement(index As Integer) As IUiaTextRange
End Interface

<System.Runtime.InteropServices.ComImport, System.Runtime.InteropServices.Guid("a543cc6a-f4ae-494b-8239-c814481187a8"),
 System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Friend Interface IUiaTextRange
    Function Clone() As IUiaTextRange
    Sub Slot04()
    Function CompareEndpoints(sourceEnd As Integer, range As IUiaTextRange, targetEnd As Integer) As Integer
    Sub Slot06()
    Sub Slot07()
    Sub Slot08()
    Sub Slot09()
    Function GetBoundingRectangles() As <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.SafeArray, SafeArraySubType:=System.Runtime.InteropServices.VarEnum.VT_R8)> Double()
    Sub Slot11()
    Function GetText(maxLength As Integer) As <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.BStr)> String
    Sub Slot13()
    Function MoveEndpointByUnit(endpoint As Integer, unit As Integer, count As Integer) As Integer
    Sub MoveEndpointByRange(sourceEnd As Integer, range As IUiaTextRange, targetEnd As Integer)
    Sub [Select]()
End Interface