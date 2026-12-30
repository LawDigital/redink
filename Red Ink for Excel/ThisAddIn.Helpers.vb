' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.Helpers.vb
' Purpose: Helper functions for the Excel Add-In including cell protection detection,
'          text extraction from ranges, undo functionality for cell modifications,
'          runtime string interpolation, and VBA module validation.
'
' Architecture:
' - GetSelectedText: Extracts text/formulas from a range, respecting cell protection
' - AreAllCellsBlocked/CellProtected: Determines if cells are protected considering
'   worksheet protection, cell lock status, and AllowEditRanges
' - GetNumberOfWords: Counts Unicode word tokens, ignoring purely numeric or symbol entries
' - UndoAction: Restores confirmed entries on their original sheet, retaining failures.
' - InterpolateAtRuntime: Replaces placeholders in templates with ThisAddIn field/property values
' - VBAModuleWorking: Validates VBA helper module availability and version
' =============================================================================


Option Strict Off   ' Late binding required for Formula2
Option Explicit On

Imports System.Diagnostics
Imports System.Text.RegularExpressions
Imports System.Windows.Forms

Partial Public Class ThisAddIn

    ''' <summary>
    ''' Extracts text or formulas from the selected range, excluding protected cells.
    ''' </summary>
    ''' <param name="selectedRange">The range to extract text from.</param>
    ''' <param name="DoFormulas">If True, includes formulas; otherwise only values.</param>
    ''' <returns>Concatenated text from all non-protected cells.</returns>
    Function GetSelectedText(selectedRange As Excel.Range, DoFormulas As Boolean) As String
        Dim selectedTextBuilder As New StringBuilder()

        For Each cell As Excel.Range In selectedRange.Cells
            If Not IsNothing(cell.Value) AndAlso Not CellProtected(cell) Then
                If CBool(cell.HasFormula) Then
                    If DoFormulas Then
                        selectedTextBuilder.AppendLine(CStr(cell.Formula))
                    End If
                Else
                    selectedTextBuilder.AppendLine(CStr(cell.Value))
                End If
            End If
        Next

        Return selectedTextBuilder.ToString()
    End Function

    ''' <summary>
    ''' Determines if all cells in the range are protected and cannot be modified.
    ''' </summary>
    ''' <param name="rng">The range to check.</param>
    ''' <returns>True if all cells are locked and the worksheet is protected; otherwise False.</returns>
    Private Function AreAllCellsBlocked(ByVal rng As Excel.Range) As Boolean
        Dim allLocked As Boolean = True ' Assume all cells are locked by default

        If rng Is Nothing Then Return False

        If rng.Worksheet.ProtectContents Then
            For Each cell As Excel.Range In rng.Cells
                If Not CellProtected(cell) Then
                    allLocked = False
                    Exit For
                End If
            Next
        Else
            allLocked = False
        End If

        Return allLocked
    End Function


    ''' <summary>
    ''' Returns the count of real words: sequences of letters (A–Z, unicode letters) that may include internal apostrophes or hyphens; numeric or symbol-only tokens are ignored.
    ''' </summary>
    ''' <param name="text">Text to evaluate.</param>
    ''' <returns>Real word count.</returns>
    Public Function GetNumberOfWords(text As String) As Integer
        If String.IsNullOrWhiteSpace(text) Then
            Return 0
        End If

        ' Pattern explanation:
        ' \b                 Word boundary
        ' [\p{L}]+           At least one Unicode letter
        ' (?:['’-][\p{L}]+)* Optional groups of (apostrophe or hyphen) + letters (e.g., don't, mother-in-law)
        ' \b                 Word boundary
        ' This excludes tokens containing digits or standalone punctuation.
        Dim pattern As String = "\b[\p{L}]+(?:['’-][\p{L}]+)*\b"

        Return Regex.Matches(text, pattern).Count
    End Function

    ''' <summary>
    ''' Determines if a specific cell is protected considering worksheet protection,
    ''' cell lock status, and AllowEditRanges.
    ''' </summary>
    ''' <param name="cell">The cell to check.</param>
    ''' <returns>True if the cell is effectively protected; otherwise False.</returns>
    Private Function CellProtected(ByVal cell As Excel.Range) As Boolean
        If Not cell.Worksheet.ProtectContents Then
            Return False
        End If

        If Not CBool(cell.Locked) Then
            Return False
        End If

        For Each aer As Excel.AllowEditRange In cell.Worksheet.Protection.AllowEditRanges
            If cell.Application.Intersect(aer.Range, cell) IsNot Nothing Then
                Return False
            End If
        Next

        Return True
    End Function

    ' Only the legacy export and cell undo change application-wide state.
    Private NotInheritable Class CommandExcelState
        Private ReadOnly _app As Microsoft.Office.Interop.Excel.Application
        Private ReadOnly _events, _screen As System.Boolean
        Private ReadOnly _calculation As Microsoft.Office.Interop.Excel.XlCalculation

        Friend Sub New(app As Microsoft.Office.Interop.Excel.Application)
            _app = app
            _screen = app.ScreenUpdating
            _events = app.EnableEvents
            _calculation = app.Calculation
        End Sub

        Friend Sub Pause()
            _app.ScreenUpdating = False
            _app.EnableEvents = False
            If _calculation <> Microsoft.Office.Interop.Excel.XlCalculation.xlCalculationManual Then
                _app.Calculation = Microsoft.Office.Interop.Excel.XlCalculation.xlCalculationManual
            End If
        End Sub

        Friend Shared Sub Cleanup(errors As System.Collections.Generic.List(Of System.String), name As System.String, action As System.Action)
            Try
                action()
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Excel restore {0} failed. {1}", name, ex.Message)
                errors.Add(name & " (" & ex.Message & ")")
            End Try
        End Sub

        Friend Sub Restore(errors As System.Collections.Generic.List(Of System.String), recalculate As System.Boolean)
            If _calculation <> Microsoft.Office.Interop.Excel.XlCalculation.xlCalculationManual Then
                Cleanup(errors, "calculation", Sub() _app.Calculation = _calculation)
            End If
            If recalculate AndAlso _calculation = Microsoft.Office.Interop.Excel.XlCalculation.xlCalculationAutomatic Then
                Cleanup(errors, "recalculation", Sub() _app.CalculateFull())
            End If
            Cleanup(errors, "events", Sub() _app.EnableEvents = _events)
            Cleanup(errors, "screen updating", Sub() _app.ScreenUpdating = _screen)
        End Sub
    End Class

    Private Shared Function CommandCellState(cell As Microsoft.Office.Interop.Excel.Range) As CellState
        Dim sheet As Microsoft.Office.Interop.Excel.Worksheet = cell.Worksheet
        Dim state As New CellState With {
            .ChatSheet = sheet,
            .CommandBook = DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook),
            .WorksheetName = sheet.Name, .CellAddress = cell.Address,
            .OldValue = cell.Value2, .OldNumberFormat = CStr(cell.NumberFormat),
            .HadFormula = CBool(cell.HasFormula)
        }
        If state.HadFormula Then
            state.OldFormula = CStr(cell.Formula)
            Try
                state.OriginalFormula2 = CStr(Microsoft.VisualBasic.Interaction.CallByName(cell, "Formula2", Microsoft.VisualBasic.CallType.Get))
            Catch ex As System.Exception When TypeOf ex Is System.MissingMemberException OrElse TypeOf ex Is System.Runtime.InteropServices.COMException
                System.Diagnostics.Trace.WriteLine("Excel undo captured the A1 formula only. " & ex.HResult.ToString("X8"))
            End Try
        End If
        Return state
    End Function

    Private Shared Sub RestoreCommandCell(state As CellState)
        Dim cell As Microsoft.Office.Interop.Excel.Range = state.ChatSheet.Range(state.CellAddress)
        If state.HadFormula Then
            ' Never reinterpret A1 text as R1C1 or substitute the cached result.
            If state.OriginalFormula2 IsNot Nothing Then
                Microsoft.VisualBasic.Interaction.CallByName(cell, "Formula2", Microsoft.VisualBasic.CallType.Let, state.OriginalFormula2)
            Else
                cell.Formula = state.OldFormula
            End If
            If Not CBool(cell.HasFormula) OrElse Not System.String.Equals(CStr(cell.Formula), state.OldFormula, System.StringComparison.Ordinal) Then
                Throw New System.InvalidOperationException("Excel did not restore the original formula.")
            End If
            If state.OriginalFormula2 IsNot Nothing AndAlso Not System.String.Equals(state.OriginalFormula2,
                CStr(Microsoft.VisualBasic.Interaction.CallByName(cell, "Formula2", Microsoft.VisualBasic.CallType.Get)), System.StringComparison.Ordinal) Then
                Throw New System.InvalidOperationException("Excel did not confirm the original Formula2.")
            End If
        ElseIf TypeOf state.OldValue Is System.String Then
            WriteLiteralCell(cell, DirectCast(state.OldValue, System.String))
        Else
            cell.Value2 = state.OldValue
            If CBool(cell.HasFormula) OrElse Not System.Object.Equals(cell.Value2, state.OldValue) Then
                Throw New System.InvalidOperationException("Excel did not restore the original value.")
            End If
        End If
        If state.OldNumberFormat IsNot Nothing Then
            cell.NumberFormat = state.OldNumberFormat
            If Not System.String.Equals(CStr(cell.NumberFormat), state.OldNumberFormat, System.StringComparison.Ordinal) Then
                Throw New System.InvalidOperationException("Excel did not restore the original number format.")
            End If
        End If
        If state.OldHorizontal IsNot Nothing Then cell.HorizontalAlignment = state.OldHorizontal
        If state.OldVertical IsNot Nothing Then cell.VerticalAlignment = state.OldVertical
    End Sub

    Private Shared Sub CheckCommandUndoTarget(app As Microsoft.Office.Interop.Excel.Application)
        Dim book As Microsoft.Office.Interop.Excel.Workbook = app.ActiveWorkbook
        Dim sheet As Microsoft.Office.Interop.Excel.Worksheet = TryCast(app.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
        Dim window As Microsoft.Office.Interop.Excel.Window = app.ActiveWindow
        If window Is Nothing OrElse sheet Is Nothing OrElse window.SelectedSheets.Count <> 1 OrElse
                Not SameExcelObject(window.ActiveSheet, sheet) Then
            Throw New System.InvalidOperationException("Activate the original worksheet and ungroup sheets first.")
        End If
        For Each state As CellState In undoStates
            If Not SameExcelObject(state.CommandBook, book) OrElse Not SameExcelObject(state.ChatSheet, sheet) OrElse
                    Not SameExcelObject(state.ChatSheet.Parent, state.CommandBook) Then
                Throw New System.InvalidOperationException("Return to the original workbook and worksheet before undoing this edit.")
            End If
        Next
    End Sub

    ' A BeforeClose event can still be cancelled. Only retire records for a workbook
    ' that has actually left the live collection. Never redirect this click to chat undo.
    Private Shared Function RetireClosedCommandBooks(app As Microsoft.Office.Interop.Excel.Application) As System.Int32
        Dim openBooks As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Workbook)()
        For Each book As Microsoft.Office.Interop.Excel.Workbook In app.Workbooks
            openBooks.Add(book)
        Next
        Return undoStates.RemoveAll(Function(item) item.CommandBook IsNot Nothing AndAlso
            Not openBooks.Exists(Function(book) SameExcelObject(book, item.CommandBook)))
    End Function

    Public Sub UndoAction()
        If undoStates.Count = 0 Then
            If HasChatUndo Then UndoChatEdit()
            Return
        End If
        Dim settings As CommandExcelState = Nothing
        Dim errors As New System.Collections.Generic.List(Of System.String)()
        Dim total As System.Int32 = undoStates.Count
        Dim restored As System.Int32 = 0
        Try
            Dim app As Microsoft.Office.Interop.Excel.Application = Globals.ThisAddIn.Application
            If RetireClosedCommandBooks(app) > 0 Then
                Throw New System.InvalidOperationException("The original workbook was closed. Its undo entries have expired.")
            End If
            CheckCommandUndoTarget(app)
            Dim last As CellState = undoStates(undoStates.Count - 1)
            If last.Layout IsNot Nothing Then
                last.Layout.Restore()
                undoStates.RemoveAt(undoStates.Count - 1)
                restored += 1
            End If
            If undoStates.Count > 0 Then
                settings = New CommandExcelState(app)
                settings.Pause()
                For i As System.Int32 = undoStates.Count - 1 To 0 Step -1
                    Dim state As CellState = undoStates(i)
                    Try
                        RestoreCommandCell(state)
                        undoStates.RemoveAt(i)
                        restored += 1
                    Catch ex As System.Exception
                        System.Diagnostics.Trace.TraceWarning("Red Ink undo failed at {0}. {1}", state.CellAddress, ex.Message)
                        If errors.Count = 0 Then errors.Add(state.CellAddress & " — " & ex.Message)
                    End Try
                Next
            End If
        Catch ex As System.Exception
            errors.Add(ex.Message)
        Finally
            If settings IsNot Nothing Then settings.Restore(errors, restored > 0)
            UpdateChatUndo()
        End Try
        If errors.Count > 0 Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox(
                $"Red Ink undo restored {restored} of {total}. {undoStates.Count} pending." & System.Environment.NewLine &
                System.String.Join(System.Environment.NewLine, errors))
        End If
    End Sub

    ''' <summary>
    ''' Replaces placeholders in a template string with values from ThisAddIn fields and properties.
    ''' Removes specific API-related placeholders before processing.
    ''' </summary>
    ''' <param name="template">The template string containing {PlaceholderName} patterns.</param>
    ''' <returns>The template with placeholders replaced by corresponding values.</returns>
    Public Function InterpolateAtRuntime(ByVal template As String) As String
        If template Is Nothing Then
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error InterpolateAtRuntime: Template is Nothing.", "Error")
            Return ""
        End If

        template = Regex.Replace(template, "{Codebasis}", "", RegexOptions.IgnoreCase)
        template = Regex.Replace(template, "{INI_DecodedAPI}", "", RegexOptions.IgnoreCase)
        template = Regex.Replace(template, "{INI_DecodedAPI_2}", "", RegexOptions.IgnoreCase)
        template = Regex.Replace(template, "{INI_APIKey}", "", RegexOptions.IgnoreCase)
        template = Regex.Replace(template, "{INI_APIKeyBack}", "", RegexOptions.IgnoreCase)
        template = Regex.Replace(template, "{INI_APIKey_2}", "", RegexOptions.IgnoreCase)
        template = Regex.Replace(template, "{INI_APIKeyBack_2}", "", RegexOptions.IgnoreCase)

        Dim result As String = template

        If Regex.IsMatch(template, "{Dictionary}", RegexOptions.IgnoreCase) Then
            Dictionary = Global.SharedLibrary.SharedLibrary.SharedMethods.GetTranslationDictionaryText(_context, TranslateLanguage)
        End If

        Dim placeholderPattern As String = "\{([^}]+)\}"
        Dim matches As MatchCollection = Regex.Matches(template, placeholderPattern)

        For Each m As Match In matches
            Dim placeholder As String = m.Value          ' e.g. "{Name}"
            Dim varName As String = m.Groups(1).Value    ' e.g. "Name"

            ' Debug.WriteLine($"placeholder = {placeholder}  Varname = {varName}")
            ' Search for Field
            Dim fieldInfo = Me.GetType().GetField(varName)
            If fieldInfo IsNot Nothing Then
                Dim fieldValue = fieldInfo.GetValue(Me)
                If fieldValue IsNot Nothing Then
                    result = result.Replace(placeholder, fieldValue.ToString())
                End If
                Continue For
            End If

            ' Search for Property
            Dim propInfo = Me.GetType().GetProperty(varName)
            If propInfo IsNot Nothing Then
                Dim propValue = propInfo.GetValue(Me)
                If propValue IsNot Nothing Then
                    result = result.Replace(placeholder, propValue.ToString())
                End If
            End If
        Next

        Return result
    End Function

    ''' <summary>
    ''' Verifies that the VBA helper module is available and meets the minimum version requirement.
    ''' </summary>
    ''' <returns>True if VBA module version is >= MinHelperVersion; otherwise False.</returns>
    Public Function VBAModuleWorking() As Boolean
        Dim xlApp As Microsoft.Office.Interop.Excel.Application = Me.Application

        Try
            ' Call the VBA function
            Dim HelperVersion As Integer = CType(xlApp.Run("CheckAppHelper"), Integer)

            If HelperVersion >= MinHelperVersion Then
                Return True
            Else
                Return False
            End If
        Catch ex As Exception
        End Try

        Return False
    End Function

    ''' <summary>
    ''' Returns True if the worksheet already contains text or values in the intended output strip.
    ''' </summary>
    Private Function WorksheetHasExistingTextInWriteArea(ByVal ws As Excel.Worksheet, ByVal startRow As Integer, ByVal startCol As Integer) As Boolean
        If ws Is Nothing Then Return False

        startRow = Math.Max(1, startRow)
        startCol = Math.Max(1, startCol)

        Try
            Dim usedRange As Excel.Range = ws.UsedRange
            If usedRange Is Nothing Then Return False

            Dim lastUsedRow As Integer = usedRange.Row + usedRange.Rows.Count - 1
            Dim lastUsedCol As Integer = usedRange.Column + usedRange.Columns.Count - 1

            If lastUsedRow < startRow OrElse lastUsedCol < startCol Then Return False

            Dim checkEndCol As Integer = Math.Min(lastUsedCol, startCol + 1)
            Dim checkRange As Excel.Range = CType(ws.Range(ws.Cells(startRow, startCol), ws.Cells(lastUsedRow, checkEndCol)), Excel.Range)
            Dim values As Object = checkRange.Value2

            If values Is Nothing Then Return False

            If TypeOf values Is Object(,) Then
                For Each value As Object In CType(values, Object(,))
                    If value IsNot Nothing AndAlso value.ToString().Trim().Length > 0 Then
                        Return True
                    End If
                Next
            Else
                Return values.ToString().Trim().Length > 0
            End If
        Catch
        End Try

        Return False
    End Function

    ''' <summary>
    ''' Warns when the output area is already occupied and, if requested, creates a new worksheet.
    ''' </summary>
    Private Function PromptForFreshWorksheetIfNeeded(ByRef ws As Excel.Worksheet, ByVal startRow As Integer, ByVal startCol As Integer, ByVal dialogTitle As String) As Boolean
        If ws Is Nothing Then Return False
        If Not WorksheetHasExistingTextInWriteArea(ws, startRow, startCol) Then Return True

        Dim targetCell As String = CType(ws.Cells(startRow, startCol), Excel.Range).Address(False, False)
        Dim answer As Integer = SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(
            "The target output area starting at " & targetCell & " already contains text." & vbCrLf & vbCrLf &
            "This may cause errors." & vbCrLf & vbCrLf &
            "Run the analysis in a new worksheet instead?",
            "Use new worksheet",
            "Keep current worksheet",
            dialogTitle
        )

        If answer <> 1 Then Return True

        Dim app As Excel.Application = Globals.ThisAddIn.Application
        Dim wb As Excel.Workbook = TryCast(app.ActiveWorkbook, Excel.Workbook)
        If wb Is Nothing Then
            SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("No active workbook was found.")
            Return False
        End If

        Try
            Dim newWs As Excel.Worksheet = CType(wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count)), Excel.Worksheet)
            newWs.Activate()
            ws = newWs
            Return True
        Catch ex As Exception
            SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Could not create a new worksheet: " & ex.Message)
            Return False
        End Try
    End Function

End Class
