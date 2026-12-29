' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.Processing.InsertIntoWorksheet.vb
' Purpose: Parses LLM response text for cell directives and applies them to the
'          active worksheet. Supports insertion of formulas, values, and threaded
'          comments with undo state capture and locale-aware formula handling.
'
' Architecture:
'   Parsing:
'     - ParseLLMResponse scans a response string for blocks starting with "[Cell:".
'       Each block is retained if it contains a top-level [Formula:], [Value:], or [Comment:].
'     - GetFormulaOrValueFromInstruction walks bracketed segments at top-level only and
'       extracts formula/value/comment content. Comments are prefixed externally via AN5.
'     - GetCellFromInstruction extracts the cell reference inside "[Cell: <addr>]".
'     - Bracket parsing uses depth tracking (FindMatchingBracket, ExtractBracketContent).
'
'   Application:
'     - ApplyLLMInstructions iterates parsed instruction blocks, resolves target cell,
'       records prior state (CellState) into undoStates (external collection), and applies
'       a formula, numeric value, text value (with cleaning), or threaded comment.
'     - Temporarily disables Excel autocorrect/list expansion/autocomplete features and
'       restores them afterward. Escape key aborts processing.
'     - Uses external helpers: DecodeTextLiterals, CleanExcelFormulaStrings, ShowCustomMessageBox,
'       GetAsyncKeyState, AN / AN5 constants, SplashScreen class.
'
'   Formula Localization:
'     - SetFormulaSafe attempts Formula2, then Formula2Local, then FormulaLocal with localized
'       list separator. If #NAME? persists it calls ConvertFormulaToLocale, replaces separators,
'       and retries. Reports COM or general errors.
'     - ConvertFormulaToLocale opens a temporary workbook, assigns an English formula to A1,
'       reads FormulaLocal, then disposes workbook and releases COM objects.
'
'   Sanitization:
'     - PreSanitizeNonJson converts RTF escape sequences, replaces \line with line breaks,
'       collapses invalid backslashes, trims wrapping single quotes, removes control characters.
'
'   Utilities:
'     - GetActiveWorksheetSafe returns ActiveSheet or first sheet of first open workbook.
'     - SizeOfWorksheet returns total used cell count of ActiveSheet.
'     - ReleaseObject releases COM objects and forces GC.
'
' External Dependencies (by usage, not defined here):
'     - undoStates (collection of CellState)
'     - CellState class
'     - AN / AN5 constants for comment tagging
'     - DecodeTextLiterals, CleanExcelFormulaStrings, ShowCustomMessageBox, GetAsyncKeyState
'     - SplashScreen
' =============================================================================

Option Strict Off           ' Allow for late binding for handling legacy comments
Option Explicit On

Imports System.Diagnostics
Imports System.Text.RegularExpressions
Imports Microsoft.Office.Interop.Excel
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    Private Enum CellInstructionKind
        Missing
        Literal
        Calculation
        Annotation
    End Enum

    ' Keep the model's explicit instruction kind through decoding and all locale fallbacks.
    Private Function ParseCellDirective(instruction As System.String, ByRef kind As CellInstructionKind) As System.String
        kind = CellInstructionKind.Missing
        If System.String.IsNullOrWhiteSpace(instruction) Then Return System.String.Empty
        Dim offset As System.Int32 = 0
        While offset < instruction.Length
            Dim opening = instruction.IndexOf("["c, offset)
            If opening < 0 Then Exit While
            Dim closing = FindMatchingBracket(instruction, opening)
            If closing < 0 Then Exit While
            Dim marker As System.String = instruction.Substring(opening + 1, closing - opening - 1)
            Dim sep As System.Int32 = marker.IndexOf(":"c)
            If sep >= 0 Then
                Select Case marker.Substring(0, sep).Trim().ToLowerInvariant()
                    Case "formula"
                        kind = CellInstructionKind.Calculation
                    Case "value"
                        kind = CellInstructionKind.Literal
                    Case "comment"
                        kind = CellInstructionKind.Annotation
                End Select
                If kind <> CellInstructionKind.Missing Then
                    Dim value As System.String = marker.Substring(sep + 1).Trim()
                    If kind = CellInstructionKind.Annotation Then
                        Dim commentMarker As System.String = AN5 & ":"
                        While value.StartsWith(commentMarker, System.StringComparison.OrdinalIgnoreCase)
                            value = value.Substring(commentMarker.Length).TrimStart()
                        End While
                        If value.Length = 0 Then Return System.String.Empty
                        Return commentMarker & " " & value
                    End If
                    Return value
                End If
            End If
            offset = closing + 1
        End While
        Return System.String.Empty
    End Function

    Private Shared Function UnwrapDirective(text As System.String, ByRef quoted As System.Boolean) As System.String
        quoted = False
        If text Is Nothing OrElse text.Length < 2 Then Return If(text, "")
        Dim first As System.Char = text(0)
        If (first <> "'"c AndAlso first <> """"c) OrElse first <> text(text.Length - 1) Then Return text
        quoted = True
        Dim inner As System.String = text.Substring(1, text.Length - 2)
        If first = "'"c Then Return inner.Replace("''", "'")
        Return inner
    End Function

    ' Only local arithmetic, cell references and known local functions run without a second decision.
    ' Unknown names may refer to external workbooks, custom code or data functions in any language.
    Private Shared ReadOnly LocalFormulaFunctions As New System.Collections.Generic.HashSet(Of System.String)(
        ("SUM SUMME SOMME SOMMA SUMIF SUMIFS SUMMEWENN SUMMEWENNS AVERAGE MITTELWERT MOYENNE MEDIA COUNT COUNTA COUNTIF COUNTIFS ANZAHL ANZAHL2 ZÄHLENWENN ZÄHLENWENNS " &
         "MIN MAX MEDIAN STDEV VAR ABS SIGN SQRT WURZEL ROUND ROUNDUP ROUNDDOWN RUNDEN AUFRUNDEN ABRUNDEN INT MOD REST POWER POTENZ EXP LOG LN PI SIN COS TAN " &
         "IF WENN SI SE IFS WENNS IFERROR WENNFEHLER SIERREUR IFNA AND UND ET OR ODER OU NOT NICHT NON ISBLANK ISTLEER ISNUMBER ISTZAHL ISERROR ISTFEHLER " &
         "DATE DATUM TODAY HEUTE NOW JETZT YEAR JAHR MONTH MONAT DAY TAG TIME ZEIT WEEKDAY WOCHENTAG EOMONTH " &
         "TEXT VALUE WERT CONCAT CONCATENATE TEXTJOIN VERKETTEN TEXTVERKETTEN LEFT LINKS RIGHT RECHTS MID TEIL LEN LÄNGE TRIM GLÄTTEN UPPER LOWER SUBSTITUTE WECHSELN FIND SEARCH " &
         "INDEX MATCH VERGLEICH VLOOKUP SVERWEIS HLOOKUP WVERWEIS XLOOKUP XVERWEIS LOOKUP FILTER SORT SORTIEREN UNIQUE EINDEUTIG ROW ROWS ZEILE ZEILEN COLUMN COLUMNS SPALTE SPALTEN " &
         "SUMPRODUCT SUMMENPRODUKT SUBTOTAL TEILERGEBNIS TRANSPOSE MTRANS SEQUENCE SEQUENZ RAND ZUFALLSZAHL TRUE FALSE WAHR FALSCH").Split(" "c),
        System.StringComparer.OrdinalIgnoreCase)

    Private Shared Function IsLocalCellAddress(value As System.String) As System.Boolean
        Dim address = System.Text.RegularExpressions.Regex.Match(value.ToUpperInvariant(), "^([A-Z]{1,3})([1-9][0-9]{0,6})$")
        If Not address.Success Then Return False
        Dim column As System.Int32 = 0
        For Each letter As System.Char In address.Groups(1).Value
            column = column * 26 + Microsoft.VisualBasic.AscW(letter) - Microsoft.VisualBasic.AscW("A"c) + 1
        Next
        Return column <= 16384 AndAlso System.Int32.Parse(address.Groups(2).Value, System.Globalization.CultureInfo.InvariantCulture) <= 1048576
    End Function

    Private Shared Function FormulaNeedsApproval(formula As System.String) As System.Boolean
        If System.String.IsNullOrWhiteSpace(formula) OrElse Not formula.StartsWith("=", System.StringComparison.Ordinal) Then Return True
        If formula.Length > 8192 OrElse System.Text.RegularExpressions.Regex.IsMatch(formula, "[\[\]|\\!']|://") Then Return True
        Dim tokens As System.String = System.Text.RegularExpressions.Regex.Replace(formula, """(?:[^""]|"""")*""", " ").Replace("$", "")
        If tokens.Contains("""") OrElse System.Text.RegularExpressions.Regex.IsMatch(tokens, "[^\p{L}0-9_.,;:$=+*/^%()<>&\s{}@-]") Then Return True
        For Each token As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(tokens, "[\p{L}_][\p{L}0-9_.]*")
            Dim name As System.String = token.Value
            Dim invocation = tokens.Substring(token.Index + token.Length).TrimStart().StartsWith("(", System.StringComparison.Ordinal)
            If invocation Then
                If Not LocalFormulaFunctions.Contains(name) Then Return True
            ElseIf Not IsLocalCellAddress(name) AndAlso Not System.Text.RegularExpressions.Regex.IsMatch(name, "^(?:TRUE|FALSE|WAHR|FALSCH)$", System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant) Then
                Return True
            End If
        Next
        Return False
    End Function

    Private Shared Function ApproveFormula(cell As Microsoft.Office.Interop.Excel.Range, formula As System.String) As System.Boolean
        If System.String.IsNullOrWhiteSpace(formula) OrElse Not formula.StartsWith("=", System.StringComparison.Ordinal) OrElse
            formula.Length > 8192 OrElse formula.IndexOf(ChrW(0)) >= 0 Then Throw New System.FormatException("Use [Formula: =expression] for a valid Excel formula.")
        If Not FormulaNeedsApproval(formula) Then Return True
        If Global.SharedLibrary.SharedLibrary.SharedMethods.IsHeadlessExecution Then Return False
        Dim question As System.String = "This formula may access external data, a defined name or an unverified function. Excel may send data when it calculates." &
            System.Environment.NewLine & cell.Worksheet.Name & "!" & cell.Address & System.Environment.NewLine & formula
        Dim approved As System.Boolean = ShowCustomYesNoBox(question, "Skip this cell", "Allow this formula once", "Red Ink — Excel formula") = 2
        System.Diagnostics.Trace.TraceInformation("Red Ink formula approval for one cell. Allowed={0}", approved)
        Return approved
    End Function

    Private Shared Sub WriteLiteralCell(cell As Microsoft.Office.Interop.Excel.Range, text As System.String)
        Dim literal As System.String = If(text, System.String.Empty).Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
        If literal.Length > 32767 OrElse literal.IndexOf(ChrW(0)) >= 0 Then Throw New System.FormatException("Excel cannot preserve the cell text. Shorten it or remove invalid characters.")
        cell.NumberFormat = "@"
        If Not System.String.Equals(CStr(cell.NumberFormat), "@", System.StringComparison.Ordinal) Then Throw New System.InvalidOperationException("Excel did not accept text format.")
        cell.Value2 = If(literal.StartsWith("'", System.StringComparison.Ordinal), "'" & literal, literal)
        Dim stored As System.Object = cell.Value2
        If CBool(cell.HasFormula) OrElse (stored IsNot Nothing AndAlso Not TypeOf stored Is System.String) OrElse
            Not System.String.Equals(If(TryCast(stored, System.String), ""), literal, System.StringComparison.Ordinal) Then
            cell.ClearContents()
            Throw New System.InvalidOperationException("Excel changed the literal text. Undo the edit and check the source.")
        End If
    End Sub

    ' Chat plans must be complete before any cell or layout is edited. Walk
    ' whole directives so a quoted value containing [Cell: ...] stays data.
    Friend Function ParseChatInstructions(response As System.String) As System.Collections.Generic.List(Of System.String)
        Dim result As New System.Collections.Generic.List(Of System.String)()
        Dim text = If(response, "").Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf).Replace(Microsoft.VisualBasic.vbCr, Microsoft.VisualBasic.vbLf)
        Dim tags As New System.Text.RegularExpressions.Regex("\[(Cell|Formula|Value|Comment)\s*:",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase Or System.Text.RegularExpressions.RegexOptions.CultureInvariant,
            System.TimeSpan.FromSeconds(1))
        Dim cursor As System.Int32 = 0
        Dim address As System.String = Nothing
        Do
            Dim token = tags.Match(text, cursor)
            If Not token.Success Then Exit Do
            Dim last = FindMatchingBracket(text, token.Index)
            If last < 0 Then Throw New System.FormatException("Unclosed Excel instruction.")
            Dim part = text.Substring(token.Index, last - token.Index + 1)
            If System.String.Equals(token.Groups(1).Value, "Cell", System.StringComparison.OrdinalIgnoreCase) Then
                If address IsNot Nothing Then Throw New System.FormatException("A cell instruction has no action.")
                address = GetCellFromInstruction(part)
                If address.Length = 0 Then Throw New System.FormatException("Invalid Excel cell address.")
            Else
                If address Is Nothing OrElse System.String.IsNullOrWhiteSpace(GetFormulaOrValueFromInstruction(part)) Then
                    Throw New System.FormatException("Each cell instruction needs its own address and action.")
                End If
                result.Add("[Cell: " & address & "] " & part)
                address = Nothing
            End If
            cursor = last + 1
        Loop
        If address IsNot Nothing Then Throw New System.FormatException("A cell instruction has no action.")
        Return result
    End Function

    ''' <summary>
    ''' Parses an LLM response string and extracts instruction blocks beginning with "[Cell:".
    ''' Retains blocks containing a top-level formula, value, or comment directive.
    ''' </summary>
    ''' <param name="Response">Full response text potentially containing multiple cell directives.</param>
    ''' <returns>List of raw instruction block strings.</returns>
    Public Function ParseLLMResponse(ByVal Response As String) As List(Of String)
        Dim instructions As New List(Of String)()
        Dim startPos As Integer, instructionEnd As Integer
        Dim tempInstruction As String
        Dim cellPattern As String

        ' Ensure we remove any newlines that might affect parsing
        ' Response = Response.Replace(vbCrLf, " ").Replace(vbLf, " ")
        Response = Response.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)

        ' Pattern for finding Cell
        cellPattern = "[Cell:"

        ' Start parsing the response
        startPos = Response.IndexOf(cellPattern, StringComparison.OrdinalIgnoreCase)

        Do While startPos >= 0
            ' Find next cell occurrence to extract the block between this and next [Cell:]
            instructionEnd = Response.IndexOf(cellPattern, startPos + cellPattern.Length, StringComparison.OrdinalIgnoreCase)

            ' If there's no further [Cell:], capture till the end of the string
            If instructionEnd = -1 Then instructionEnd = Response.Length

            ' Extract the instruction block between the current and next [Cell:]
            tempInstruction = Response.Substring(startPos, instructionEnd - startPos)

            ' Only keep blocks that contain a top-level action (ignore nested brackets inside other brackets)
            Dim extracted As String = GetFormulaOrValueFromInstruction(tempInstruction)
            Dim hasAction As Boolean = Not String.IsNullOrWhiteSpace(extracted) OrElse
                                       tempInstruction.IndexOf(AN5 & ":", StringComparison.OrdinalIgnoreCase) >= 0

            If hasAction Then
                instructions.Add(tempInstruction)
            End If

            ' Move to the next instruction start, exit if at the end
            startPos = Response.IndexOf(cellPattern, instructionEnd, StringComparison.OrdinalIgnoreCase)
        Loop

        Return instructions
    End Function

    ''' <summary>
    ''' Returns the active worksheet or the first worksheet of the first open workbook if ActiveSheet is unavailable.
    ''' </summary>
    ''' <param name="app">Excel application instance.</param>
    ''' <returns>Worksheet instance or Nothing if none found.</returns>
    Private Function GetActiveWorksheetSafe(app As Excel.Application) As Worksheet
        ' Try the currently active sheet
        Dim ws = TryCast(app.ActiveSheet, Worksheet)
        If ws IsNot Nothing Then Return ws

        ' Fallback: first worksheet of first open workbook
        For Each wb As Workbook In app.Workbooks
            If wb IsNot Nothing AndAlso wb.Worksheets.Count > 0 Then
                Return CType(wb.Worksheets(1), Worksheet)
            End If
        Next

        Return Nothing
    End Function

    ''' <summary>
    ''' Applies a list of instruction blocks to the active worksheet. Handles formulas, values, and comments.
    ''' Records prior cell state for undo logic and temporarily disables certain Excel automation features.
    ''' Escape key aborts processing early.
    ''' If the worksheet contains a Liftlock trigger cell, protection is temporarily lifted and restored after processing.
    ''' </summary>
    ''' <param name="instructions">List of parsed instruction blocks.</param>
    ''' <param name="DoAlsoBubbles">Flag currently unused in the conditional branch (retained for interface consistency).</param>
    Sub ApplyLLMInstructions(ByVal instructions As List(Of String), DoAlsoBubbles As Boolean,
                             Optional chatSheet As Microsoft.Office.Interop.Excel.Worksheet = Nothing,
                             Optional ByRef completed As System.Boolean = True,
                             Optional chatUndo As ChatUndoStep = Nothing,
                             Optional current As System.Func(Of System.Boolean) = Nothing)

        Dim instruction As String
        Dim cellAddress As String
        Dim formulaOrValue As String
        Dim actionKind As CellInstructionKind
        Dim ii As Integer

        ' Get the active Excel application and sheet
        Dim excelApp As Excel.Application = Globals.ThisAddIn.Application
        If (current IsNot Nothing AndAlso Not current()) OrElse (chatSheet IsNot Nothing AndAlso excelApp.ActiveSheet IsNot chatSheet) Then Throw New System.InvalidOperationException("Return to the original worksheet.")
        Dim activeSheet As Worksheet = If(chatSheet, GetActiveWorksheetSafe(excelApp))

        If activeSheet Is Nothing Then
            ShowCustomMessageBox("No worksheet available to apply instructions.")
            Exit Sub
        End If

        ii = 0
        If chatUndo Is Nothing Then undoStates.Clear()

        ' Read every option before changing Excel or unlocking the sheet.
        Dim prevAutoFillFormulasInLists As System.Boolean = excelApp.AutoCorrect.AutoFillFormulasInLists
        Dim prevAutoExpandListRange As System.Boolean = excelApp.AutoCorrect.AutoExpandListRange
        Dim prevEnableAutoComplete As System.Boolean = excelApp.EnableAutoComplete
        Dim prevExtendList As System.Boolean = excelApp.ExtendList
        Dim lockInfo As LiftlockInfo = Nothing
        Dim splash As New SplashScreen("Implementing... press 'Esc' to abort")
        Try
            splash.Show()
            splash.Refresh()
            If current IsNot Nothing AndAlso Not current() Then
                completed = False
                Return
            End If
            excelApp.AutoCorrect.AutoFillFormulasInLists = False
            excelApp.AutoCorrect.AutoExpandListRange = False
            excelApp.EnableAutoComplete = False
            excelApp.ExtendList = False
            lockInfo = TryLiftProtection(activeSheet)

            ' Loop through the parsed instructions and ask for confirmation before applying
            For Each instruction In instructions
                If (current IsNot Nothing AndAlso Not current()) OrElse (chatSheet IsNot Nothing AndAlso excelApp.ActiveSheet IsNot chatSheet) Then
                    completed = False
                    Exit For
                End If

                If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then
                    completed = False
                    Exit For
                End If
                If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And 1) <> 0 Then
                    completed = False
                    Exit For
                End If

                cellAddress = GetCellFromInstruction(instruction)
                formulaOrValue = ParseCellDirective(instruction, actionKind)
                If actionKind = CellInstructionKind.Missing OrElse System.String.IsNullOrWhiteSpace(formulaOrValue) Then
                    completed = False
                    Continue For
                End If

                'If Not String.IsNullOrWhiteSpace(cellAddress) AndAlso Not String.IsNullOrWhiteSpace(formulaOrValue) Then
                If Not String.IsNullOrWhiteSpace(cellAddress) Then
                    ii += 1

                    Try
                        If activeSheet IsNot Nothing AndAlso IsLocalCellAddress(cellAddress) Then
                            Dim targetRange As Range
                            Try
                                ' Ensure the address is valid before accessing it
                                If Regex.IsMatch(cellAddress, "^[A-Z]+\d+$") Then
                                    targetRange = activeSheet.Range(cellAddress)

                                    If targetRange.MergeCells Then targetRange = CType(targetRange.MergeArea.Cells(1, 1), Microsoft.Office.Interop.Excel.Range)
                                    Dim priorCell As ChatCellImage = Nothing
                                    Dim quoted As System.Boolean = False
                                    If actionKind <> CellInstructionKind.Annotation Then
                                        formulaOrValue = UnwrapDirective(formulaOrValue, quoted)
                                        If actionKind = CellInstructionKind.Calculation Then
                                            formulaOrValue = CleanExcelFormulaStrings(formulaOrValue)
                                            If Not ApproveFormula(targetRange, formulaOrValue) Then
                                                completed = False
                                                Continue For
                                            End If
                                            If current IsNot Nothing AndAlso Not current() Then
                                                completed = False
                                                Exit For
                                            End If
                                        End If
                                        If chatUndo IsNot Nothing Then
                                            priorCell = New ChatCellImage(targetRange)
                                        Else
                                            undoStates.Add(New CellState With {
                                                .WorksheetName = targetRange.Worksheet.Name,
                                                .ChatSheet = chatSheet,
                                                .OldHorizontal = If(chatSheet Is Nothing, Nothing, targetRange.HorizontalAlignment),
                                                .OldVertical = If(chatSheet Is Nothing, Nothing, targetRange.VerticalAlignment),
                                                .CellAddress = targetRange.Address,
                                                .OldValue = targetRange.Value2,
                                                .OldNumberFormat = CStr(targetRange.NumberFormat),
                                                .HadFormula = CBool(targetRange.HasFormula),
                                                .OldFormula = If(CBool(targetRange.HasFormula), CStr(targetRange.Formula), "")})
                                        End If
                                    End If

                                    Try
                                        If actionKind = CellInstructionKind.Annotation Then

                                            ' Add a comment to the cell
                                            Dim commentText As String = formulaOrValue.Trim()
                                            commentText = DecodeTextLiterals(commentText)
                                            If commentText <> $"{AN5}: " Then
                                                Dim commentTarget As System.Object = targetRange
                                                Dim parentNote As System.Object = commentTarget.CommentThreaded
                                                Dim added As System.Object
                                                If parentNote Is Nothing Then
                                                    added = commentTarget.AddCommentThreaded(commentText)
                                                Else
                                                    added = parentNote.AddReply(commentText)
                                                End If
                                                If chatUndo IsNot Nothing Then chatUndo.NoteAdded(added)
                                            End If

                                        ElseIf actionKind = CellInstructionKind.Calculation Then
                                            If chatSheet Is Nothing OrElse CStr(targetRange.NumberFormat) = "@" Then targetRange.NumberFormat = "General"
                                            AssignApprovedFormula(targetRange, formulaOrValue, excelApp)
                                            If chatSheet IsNot Nothing AndAlso Not CBool(targetRange.HasFormula) Then
                                                Throw New System.InvalidOperationException("Excel did not confirm the formula.")
                                            End If
                                        Else
                                            Dim number As System.Double
                                            If Not quoted AndAlso System.Double.TryParse(formulaOrValue, System.Globalization.NumberStyles.Float Or System.Globalization.NumberStyles.AllowThousands,
                                                System.Globalization.CultureInfo.CurrentCulture, number) AndAlso Not System.Double.IsNaN(number) AndAlso Not System.Double.IsInfinity(number) Then
                                                targetRange.Value2 = number
                                            Else
                                                WriteLiteralCell(targetRange, DecodeTextLiterals(formulaOrValue))
                                                If chatSheet IsNot Nothing Then
                                                    Dim priorFormat As System.String = If(priorCell Is Nothing, undoStates(undoStates.Count - 1).OldNumberFormat, priorCell.FormatCode)
                                                    If priorFormat <> "General" AndAlso priorFormat <> "@" Then targetRange.NumberFormat = priorFormat
                                                End If
                                            End If

                                        End If
                                        If chatSheet IsNot Nothing AndAlso actionKind <> CellInstructionKind.Annotation AndAlso formulaOrValue.Length > 0 Then
                                            targetRange.HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignLeft
                                            targetRange.VerticalAlignment = Microsoft.Office.Interop.Excel.XlVAlign.xlVAlignTop
                                        End If
                                    Finally
                                        If priorCell IsNot Nothing Then priorCell.Record(targetRange, chatUndo)
                                    End Try
                                Else
                                    completed = False
                                    Debug.WriteLine($"Invalid cell address: {cellAddress}")
                                End If
                            Catch ex As Exception
                                completed = False
                                If ex.Message.Contains("HRESULT: 0x800A03EC") Then
                                    ShowCustomMessageBox($"Error: Excel rejected the formula or value '{formulaOrValue}' that {AN} tried to assign to the cell {cellAddress}.")
                                Else
                                    ShowCustomMessageBox($"An error occurred when trying to insert the formula or value '{formulaOrValue}' in cell {cellAddress}: {ex.Message}")
                                End If
                            End Try
                        Else
                            completed = False
                            Debug.WriteLine($"Invalid or missing cell address: {cellAddress}")
                        End If
                    Catch ex As Exception
                        completed = False
                        If ex.Message.Contains("HRESULT: 0x800A03EC") Then
                            ShowCustomMessageBox($"Error: Excel rejected the formula '{formulaOrValue}' that {AN} tried to assign to the cell {cellAddress}.")
                        Else
                            ShowCustomMessageBox($"An error occurred when trying to insert the formula '{formulaOrValue}' in cell {cellAddress}: {ex.Message}")
                        End If
                    End Try
                End If
            Next

        Finally
            ' A failing COM setter must not skip re-protection or other cleanup.
            Dim failures As New System.Collections.Generic.List(Of System.String)()
            FinishExcelStep("sheet protection", Sub() ReprotectWorksheet(activeSheet, lockInfo, True), failures)
            FinishExcelStep("AutoFillFormulasInLists", Sub() excelApp.AutoCorrect.AutoFillFormulasInLists = prevAutoFillFormulasInLists, failures)
            FinishExcelStep("AutoExpandListRange", Sub() excelApp.AutoCorrect.AutoExpandListRange = prevAutoExpandListRange, failures)
            FinishExcelStep("EnableAutoComplete", Sub() excelApp.EnableAutoComplete = prevEnableAutoComplete, failures)
            FinishExcelStep("ExtendList", Sub() excelApp.ExtendList = prevExtendList, failures)
            FinishExcelStep("progress window", Sub() splash.Close(), failures)
            If failures.Count > 0 Then
                completed = False
                Throw New System.InvalidOperationException("Check Excel. Could not restore " & System.String.Join(", ", failures) & ".")
            End If
        End Try
    End Sub

    Private Shared Sub FinishExcelStep(name As System.String, operation As System.Action,
                                       failures As System.Collections.Generic.List(Of System.String))
        Try
            operation()
        Catch ex As System.Exception
            failures.Add(name)
            System.Diagnostics.Trace.WriteLine("Excel.Restore " & name & " " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    ''' <summary>
    ''' Sanitizes a raw non-JSON text payload with possible RTF escape sequences and extraneous characters.
    ''' </summary>
    ''' <param name="raw">Input raw string.</param>
    ''' <returns>Cleaned string after transformations.</returns>
    Private Function PreSanitizeNonJson(raw As String) As String
        If String.IsNullOrWhiteSpace(raw) Then Return raw

        ' 1. Convert RTF unicode escapes: \u####?  (decimal to hex → actual char)
        raw = Regex.Replace(raw, "\\u(-?\d+)\?", Function(m)
                                                     Dim dec = Integer.Parse(m.Groups(1).Value)
                                                     Return ChrW(dec)
                                                 End Function)

        ' 2. Replace RTF line markers
        raw = Regex.Replace(raw, "(?i)\\line", vbCrLf)

        ' 3. Collapse excessive backslashes that are not valid JSON escapes (optional)
        ' Leave valid JSON escapes (\n, \r, \t, \") alone
        raw = Regex.Replace(raw, "\\\\(?![nrt""\\/u])", "\")

        ' 4. Strip leading / trailing single quotes the LLM sometimes wraps around payload
        raw = raw.Trim()
        If raw.StartsWith("'") AndAlso raw.EndsWith("'") AndAlso raw.Length > 2 Then
            raw = raw.Substring(1, raw.Length - 2).Trim()
        End If

        ' 5. Remove zero-width or control chars except CR/LF/TAB
        raw = New String(raw.Where(Function(c) AscW(c) >= 32 OrElse c = vbCr OrElse c = vbLf OrElse c = vbTab).ToArray())

        Return raw
    End Function

    ''' <summary>
    ''' Safely assigns a formula to a cell with multi-step locale fallback: Formula2, Formula2Local,
    ''' FormulaLocal with localized list separator, then localized function name conversion.
    ''' Reports #NAME? rejection and COM/general errors.
    ''' </summary>
    ''' <param name="cell">Target Excel.Range.</param>
    ''' <param name="formulaOrValue">English formula string.</param>
    ''' <param name="excelApp">Excel application for locale info.</param>
    Public Sub SetFormulaSafe(cell As Excel.Range, formulaOrValue As String, excelApp As Excel.Application)
        If ApproveFormula(cell, formulaOrValue) Then AssignApprovedFormula(cell, formulaOrValue, excelApp)
    End Sub

    Private Sub AssignApprovedFormula(cell As Microsoft.Office.Interop.Excel.Range, formulaOrValue As System.String, excelApp As Microsoft.Office.Interop.Excel.Application)
        ' 0. Get the list separator (in DE it is ";")
        Dim localSep As String = CStr(excelApp.International(XlApplicationInternational.xlListSeparator))

        ' 1. English base string
        Dim englishFormula As String = formulaOrValue

        Try
                    Dim assigned As System.Boolean = False
            Try
                cell.Formula2 = englishFormula
                assigned = True
            Catch ex1 As System.Runtime.InteropServices.COMException When ex1.ErrorCode = &H800A03EC
                ' 0x800A03EC = locale error
                ' → attempt Formula2Local
                Try
                    cell.Formula2Local = englishFormula
                    assigned = True
                Catch ex2 As System.Runtime.InteropServices.COMException
                    ' ignore, handled below
                End Try
            End Try

            ' 2b. If the formula was not accepted at all (no formula in cell),
            '     the LLM may have sent a localized formula (e.g. =SUMME on English Excel).
            '     Try FormulaLocal directly with the raw string before further fallbacks.
            If Not assigned OrElse Not CBool(cell.HasFormula) Then
                Try
                    cell.FormulaLocal = englishFormula
                    assigned = True
                Catch ex2b As System.Runtime.InteropServices.COMException
                    ' ignore, handled below
                End Try
            End If
            If Not assigned OrElse Not CBool(cell.HasFormula) Then Throw New System.FormatException("Excel rejected the formula. Check its syntax.")
            ' 3. If #NAME? appears, retry with FormulaLocal and localized separator
            If CBool(cell.HasFormula) AndAlso Trim(cell.Text.ToString()) = "#NAME?" Then
                Try
                    cell.FormulaLocal = englishFormula.Replace(",", localSep)
                Catch ex3 As System.Runtime.InteropServices.COMException
                    ' ignore
                End Try

                ' 4. If still #NAME? → translate names
                If Trim(cell.Text.ToString()) = "#NAME?" Then
                    Dim converted As String = Trim(ConvertFormulaToLocale(englishFormula, excelApp))
                    If Not String.IsNullOrEmpty(converted) Then
                        converted = converted.Replace(",", localSep)
                        Try
                            cell.FormulaLocal = converted
                        Catch ex4 As System.Runtime.InteropServices.COMException
                            ShowCustomMessageBox($"Failed to set converted formula: {ex4.Message}")
                        End Try
                    End If

                    ' 5. Final check
                    If Trim(cell.Text.ToString()) = "#NAME?" Then
                        ShowCustomMessageBox(
                        $"Excel rejected the formula '{englishFormula}' for cell {cell.Address}. Resulted in #NAME?."
                    )
                    End If
                End If
            End If

            ' 6. General COM error
        Catch comEx As System.Runtime.InteropServices.COMException
            ShowCustomMessageBox($"COM Error setting formula: {comEx.Message}")

            ' 7. Other errors
        Catch ex As System.Exception
            ShowCustomMessageBox($"General error setting formula: {ex.Message}")
        End Try
    End Sub

    ''' <summary>
    ''' Converts an English formula string to a localized variant using a temporary workbook.
    ''' </summary>
    ''' <param name="englishFormula">English formula text.</param>
    ''' <param name="excelApp">Excel application instance.</param>
    ''' <returns>Localized formula or the original English on failure.</returns>
    Private Function ConvertFormulaToLocale(ByVal englishFormula As String, ByVal excelApp As Excel.Application) As String
        Dim wb As Workbook = Nothing
        Dim ws As Worksheet = Nothing
        Dim localizedFormula As String = englishFormula   ' default fallback

        Dim previousScreenUpdating As Boolean = excelApp.ScreenUpdating
        Dim previousDisplayAlerts As Boolean = excelApp.DisplayAlerts

        Try
            excelApp.ScreenUpdating = False
            excelApp.DisplayAlerts = False

            ' Create temporary workbook (safer than adding a sheet to the active workbook)
            wb = excelApp.Workbooks.Add()
            ws = CType(wb.Sheets(1), Worksheet)

            Dim tempRange As Excel.Range = ws.Range("A1")
            tempRange.Formula = englishFormula

            localizedFormula = CStr(tempRange.FormulaLocal)
        Catch
            ' Ignore: fallback (englishFormula) already set
        Finally
            ' Ensure workbook is closed even if an error occurred
            Try
                If wb IsNot Nothing Then wb.Close(SaveChanges:=False)
            Catch
                ' Suppress close errors
            End Try

            ' Restore UI state
            excelApp.DisplayAlerts = previousDisplayAlerts
            excelApp.ScreenUpdating = previousScreenUpdating

            ' Release COM objects after closing
            If ws IsNot Nothing Then ReleaseObject(ws)
            If wb IsNot Nothing Then ReleaseObject(wb)
        End Try

        Return localizedFormula
    End Function

    ''' <summary>
    ''' Returns total number of used cells (rows * columns) in the active sheet.
    ''' </summary>
    ''' <returns>Total cell count or 0 on error.</returns>
    Public Function SizeOfWorksheet() As Integer
        Try
            Dim excelApp As Excel.Application = CType(Runtime.InteropServices.Marshal.GetActiveObject("Excel.Application"), Excel.Application)
            Dim activeSheet As Worksheet = CType(excelApp.ActiveSheet, Worksheet)
            Dim usedRange As Excel.Range = activeSheet.UsedRange

            Dim rowCount As Integer = usedRange.Rows.Count
            Dim colCount As Integer = usedRange.Columns.Count
            Dim totalCells As Integer = rowCount * colCount

            Return totalCells

        Catch ex As System.Exception
            ShowCustomMessageBox("Error in SizeOfWorksheet: " & ex.Message)
        End Try

        Return 0

    End Function

    ''' <summary>
    ''' Releases a COM object reference if it is not Nothing using Marshal.ReleaseComObject,
    ''' sets the reference to Nothing, then forces a garbage collection. Swallows release exceptions.
    ''' </summary>
    ''' <param name="obj">COM object reference variable to release.</param>

    Private Sub ReleaseObject(ByVal obj As Object)
        Try
            If obj IsNot Nothing Then
                System.Runtime.InteropServices.Marshal.ReleaseComObject(obj)
                obj = Nothing
            End If
        Catch ex As Exception
            obj = Nothing
        Finally
            GC.Collect()
        End Try
    End Sub

    ''' <summary>
    ''' Extracts the cell reference token from an instruction block that starts with "[Cell: ".
    ''' </summary>
    ''' <param name="instruction">Instruction block.</param>
    ''' <returns>Cell address string or empty string.</returns>
    Function GetCellFromInstruction(ByVal instruction As String) As String
        Dim address = System.Text.RegularExpressions.Regex.Match(If(instruction, ""), "(?i)^\s*\[Cell:\s*\$?([a-z]{1,3})\$?([1-9]\d{0,6})\s*\]")
        If Not address.Success Then Return System.String.Empty
        Dim target As System.String = address.Groups(1).Value.ToUpperInvariant() & address.Groups(2).Value
        Return If(IsLocalCellAddress(target), target, System.String.Empty)
    End Function

    ''' <summary>
    ''' Extracts either a formula, value, or comment content from a top-level directive inside an instruction block.
    ''' Walks bracket nesting depth to skip unrelated nested segments.
    ''' </summary>
    ''' <param name="instruction">Instruction block string.</param>
    ''' <returns>Extracted formula/value/comment text or empty string.</returns>
    Public Function GetFormulaOrValueFromInstruction(ByVal instruction As String) As String
        Dim kind As CellInstructionKind
        Return ParseCellDirective(instruction, kind)
    End Function

    ' Helpers used by GetFormulaOrValueFromInstruction

    ''' <summary>
    ''' Determines if a string starts with a given prefix at a specified index using case-insensitive comparison.
    ''' </summary>
    Private Function StartsWithAt(s As String, prefix As String, index As Integer) As Boolean
        If index + prefix.Length > s.Length Then Return False
        Return s.IndexOf(prefix, index, StringComparison.OrdinalIgnoreCase) = index
    End Function

    ''' <summary>
    ''' Extracts content between a top-level opening '[' and its matching closing ']' after a tag prefix length.
    ''' </summary>
    Private Function ExtractBracketContent(s As String, openBracketIndex As Integer, tagLen As Integer) As String
        Dim closeIndex As Integer = FindMatchingBracket(s, openBracketIndex)
        If closeIndex = -1 Then Return String.Empty
        Dim contentStart As Integer = openBracketIndex + tagLen
        Dim len As Integer = closeIndex - contentStart
        If len <= 0 Then Return String.Empty
        Return s.Substring(contentStart, len).Trim()
    End Function

    ''' <summary>
    ''' Finds the matching closing bracket for a '[' starting at openBracketIndex, accounting for nested brackets.
    ''' </summary>
    Private Function FindMatchingBracket(s As String, openBracketIndex As Integer) As Integer
        Dim depth As Integer = 0
        For j As Integer = openBracketIndex To s.Length - 1
            Dim c As Char = s(j)
            If c = "["c Then
                depth += 1
            ElseIf c = "]"c Then
                depth -= 1
                If depth = 0 Then
                    Return j
                End If
            End If
        Next
        Return -1
    End Function

    ' -------------------------------------------------------------------------
    ' Worksheet Protection Lift/Restore via in-cell trigger
    ' -------------------------------------------------------------------------

    ''' <summary>
    ''' <summary>
    ''' Result of scanning the worksheet for a Liftlock trigger cell.
    ''' </summary>
    Private Structure LiftlockInfo
        ''' <summary>True if a trigger cell was found and the sheet is currently protected.</summary>
        Public Found As Boolean
        ''' <summary>Password extracted from the trigger (empty string if none).</summary>
        Public Password As String
        ''' <summary>True if the sheet was actually unprotected by <see cref="TryLiftProtection"/>.</summary>
        Public WasUnprotected As Boolean

        ' --- Captured protection settings (read BEFORE unprotecting) ---
        ''' <summary>Whether drawing objects were protected.</summary>
        Public DrawingObjects As Boolean
        ''' <summary>Whether contents (cells) were protected.</summary>
        Public Contents As Boolean
        ''' <summary>Whether scenarios were protected.</summary>
        Public Scenarios As Boolean
        ''' <summary>Whether formatting cells was allowed.</summary>
        Public AllowFormattingCells As Boolean
        ''' <summary>Whether formatting columns was allowed.</summary>
        Public AllowFormattingColumns As Boolean
        ''' <summary>Whether formatting rows was allowed.</summary>
        Public AllowFormattingRows As Boolean
        ''' <summary>Whether inserting columns was allowed.</summary>
        Public AllowInsertingColumns As Boolean
        ''' <summary>Whether inserting rows was allowed.</summary>
        Public AllowInsertingRows As Boolean
        ''' <summary>Whether inserting hyperlinks was allowed.</summary>
        Public AllowInsertingHyperlinks As Boolean
        ''' <summary>Whether deleting columns was allowed.</summary>
        Public AllowDeletingColumns As Boolean
        ''' <summary>Whether deleting rows was allowed.</summary>
        Public AllowDeletingRows As Boolean
        ''' <summary>Whether sorting was allowed.</summary>
        Public AllowSorting As Boolean
        ''' <summary>Whether auto-filtering was allowed.</summary>
        Public AllowFiltering As Boolean
        ''' <summary>Whether using pivot tables was allowed.</summary>
        Public AllowUsingPivotTables As Boolean
    End Structure

    ''' <summary>
    ''' Scans the active worksheet's UsedRange for a cell whose text value contains
    ''' <c>redink_Liftlock</c> or <c>ri_Liftlock</c> (case-insensitive).
    ''' Supports the forms:
    '''   <c>redink_Liftlock</c>  /  <c>ri_Liftlock</c>          → no password
    '''   <c>redink_Liftlock = myPwd</c>  /  <c>ri_Liftlock = myPwd</c>  → with password
    ''' If found and the worksheet is protected, unprotects it and returns info for later re-protection.
    ''' Uses Range.Find for a fast single-pass search instead of iterating every cell.
    ''' </summary>
    ''' <param name="ws">The worksheet to scan.</param>
    ''' <returns>A <see cref="LiftlockInfo"/> describing the outcome.</returns>
    Private Function TryLiftProtection(ws As Microsoft.Office.Interop.Excel.Worksheet) As LiftlockInfo
        Dim info As New LiftlockInfo With {.Found = False, .Password = "", .WasUnprotected = False}

        If ws Is Nothing Then Return info
        If Not ws.ProtectContents Then Return info  ' Nothing to lift

        ' Capture current protection settings BEFORE unprotecting
        Try
            Dim prot As Excel.Protection = ws.Protection
            info.DrawingObjects = ws.ProtectDrawingObjects
            info.Contents = ws.ProtectContents
            info.Scenarios = ws.ProtectScenarios
            info.AllowFormattingCells = prot.AllowFormattingCells
            info.AllowFormattingColumns = prot.AllowFormattingColumns
            info.AllowFormattingRows = prot.AllowFormattingRows
            info.AllowInsertingColumns = prot.AllowInsertingColumns
            info.AllowInsertingRows = prot.AllowInsertingRows
            info.AllowInsertingHyperlinks = prot.AllowInsertingHyperlinks
            info.AllowDeletingColumns = prot.AllowDeletingColumns
            info.AllowDeletingRows = prot.AllowDeletingRows
            info.AllowSorting = prot.AllowSorting
            info.AllowFiltering = prot.AllowFiltering
            info.AllowUsingPivotTables = prot.AllowUsingPivotTables
        Catch ex As System.Exception
            ' Never lift a protection state that cannot be reconstructed.
            System.Diagnostics.Trace.WriteLine("Excel.Protection.Read " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            Return info
        End Try

        Dim used As Excel.Range = Nothing
        Try
            used = ws.UsedRange
        Catch
            Return info
        End Try
        If used Is Nothing Then Return info

        ' Try both prefixes: "redink_liftlock" (AN2) and "ri_liftlock" (AN5)
        Dim prefixes() As String = {AN2 & "_liftlock", AN5 & "_liftlock"}

        For Each prefix In prefixes
            Dim found As Excel.Range = Nothing
            Try
                found = used.Find(
                    What:=prefix,
                    LookIn:=Excel.XlFindLookIn.xlValues,
                    LookAt:=Excel.XlLookAt.xlPart,
                    SearchOrder:=Excel.XlSearchOrder.xlByRows,
                    SearchDirection:=Excel.XlSearchDirection.xlNext,
                    MatchCase:=False)
            Catch
                ' COM error – skip this prefix
                Continue For
            End Try

            If found IsNot Nothing Then
                info.Found = True

                ' Extract the cell text and parse an optional password
                Dim cellText As String = CStr(found.Value).Trim()

                ' Find the trigger inside the cell text (case-insensitive)
                Dim idx As Integer = cellText.IndexOf(prefix, StringComparison.OrdinalIgnoreCase)
                If idx >= 0 Then
                    Dim remainder As String = cellText.Substring(idx + prefix.Length).Trim()
                    If remainder.StartsWith("=") Then
                        info.Password = remainder.Substring(1).Trim()
                    End If
                End If

                ' Attempt to unprotect
                Try
                    If String.IsNullOrEmpty(info.Password) Then
                        ws.Unprotect()
                    Else
                        ws.Unprotect(info.Password)
                    End If
                    info.WasUnprotected = True
                Catch
                    ' Wrong password or structure-level protection – cannot lift
                    info.WasUnprotected = False
                End Try

                Exit For  ' First match wins
            End If
        Next

        Return info
    End Function

    ''' <summary>
    ''' Re-applies worksheet protection that was previously lifted by <see cref="TryLiftProtection"/>.
    ''' Only acts when the info indicates the sheet was actually unprotected.
    ''' </summary>
    ''' <param name="ws">The worksheet to re-protect.</param>
    ''' <param name="info">The <see cref="LiftlockInfo"/> returned by <see cref="TryLiftProtection"/>.</param>
    Private Sub ReprotectWorksheet(ws As Microsoft.Office.Interop.Excel.Worksheet, info As LiftlockInfo, Optional verify As System.Boolean = False)
        If ws Is Nothing OrElse Not info.WasUnprotected Then Return
        Try
            ws.Protect(
                Password:=If(String.IsNullOrEmpty(info.Password), Type.Missing, info.Password),
                DrawingObjects:=info.DrawingObjects,
                Contents:=info.Contents,
                Scenarios:=info.Scenarios,
                AllowFormattingCells:=info.AllowFormattingCells,
                AllowFormattingColumns:=info.AllowFormattingColumns,
                AllowFormattingRows:=info.AllowFormattingRows,
                AllowInsertingColumns:=info.AllowInsertingColumns,
                AllowInsertingRows:=info.AllowInsertingRows,
                AllowInsertingHyperlinks:=info.AllowInsertingHyperlinks,
                AllowDeletingColumns:=info.AllowDeletingColumns,
                AllowDeletingRows:=info.AllowDeletingRows,
                AllowSorting:=info.AllowSorting,
                AllowFiltering:=info.AllowFiltering,
                AllowUsingPivotTables:=info.AllowUsingPivotTables)
            If verify AndAlso info.Contents AndAlso Not ws.ProtectContents Then Throw New System.InvalidOperationException("Check worksheet protection.")
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("Excel.Protection.Restore " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            If verify Then Throw New System.InvalidOperationException("Excel could not restore worksheet protection. Check the original sheet.", ex)
        End Try
    End Sub


End Class
