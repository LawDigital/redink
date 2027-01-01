' Part of "Red Ink" (Red Ink for Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' Do not put code in the customer's workbook or change Excel trust settings.
    ' A temporary workbook isolates the VBA project, NOT what approved VBA can do.
    Friend NotInheritable Class ChatVba
        Private Shared _running As System.Boolean

        Friend Shared ReadOnly Property Running As System.Boolean
            Get
                Return _running
            End Get
        End Property

        Private Shared Function Member(instance As System.Object, name As System.String) As System.Object
            Return Microsoft.VisualBasic.Interaction.CallByName(instance, name, Microsoft.VisualBasic.CallType.Get)
        End Function

        Private Shared Function ModuleText(moduleCode As System.Object) As System.String
            Dim count = CInt(Member(moduleCode, "CountOfLines"))
            If count = 0 Then Return ""
            Return CStr(Microsoft.VisualBasic.Interaction.CallByName(moduleCode, "Lines", Microsoft.VisualBasic.CallType.Get,
                1, count)).TrimEnd(Microsoft.VisualBasic.ChrW(13), Microsoft.VisualBasic.ChrW(10))
        End Function

        Private Const ProjectStep As System.String = "Workbook.VBProject"
        Private Const ComponentsStep As System.String = "VBProject.VBComponents"
        Private Const ProbeStep As System.String = "running the fixed VBA test (Application.Run)"

        ' Office automation can wrap a COM failure. Report the actual error code
        ' without logging workbook names, source text or untrusted exception messages.
        Friend Shared Function DiagnosticCode(ex As System.Exception) As System.String
            Dim cause = ex.GetBaseException()
            Return cause.GetType().Name & " 0x" & cause.HResult.ToString("X8", System.Globalization.CultureInfo.InvariantCulture)
        End Function

        Private Shared Sub LogStage(stage As System.String, ex As System.Exception)
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_VBA", stage & " " & DiagnosticCode(ex))
        End Sub

        Private Shared Function FailureText(stage As System.String, ex As System.Exception, attempted As System.Boolean) As System.String
            Dim code = DiagnosticCode(ex)
            Select Case stage
                Case ProjectStep, ComponentsStep
                    ' A generic Excel error (including 1004) does not identify a policy.
                    Dim problem = If(stage = ProjectStep, "Cannot access the temporary VBA project",
                        "Excel opened the temporary VBA project but could not read its modules")
                    Return problem & " (" & stage & ", " & code & "). Inky ran no VBA. " &
                        "Project access is separate from running macros. In Excel, check File > Options > Trust Center > " &
                        "Trust Center Settings > Macro Settings. Under Developer Macro Settings, look for " &
                        """Trust access to the VBA project object model"". If managed, ask IT."
                Case ProbeStep
                    Return "Excel created the test module but could not call its test function (Application.Run, " & code &
                        "). No proposed code ran."
            End Select
            Dim detail = If(TypeOf ex Is System.InvalidOperationException, ". " & ex.Message, " (" & code & ").")
            Return "Excel stopped while " & stage & detail &
                If(attempted, " Check the workbook. Some changes may have been made.", " No proposed code ran.")
        End Function

        ' Compare the whole module, including the host wrapper. A blank separator
        ' after Option Explicit and indentation can be added by the editor. Preserve
        ' every statement, token boundary, literal, comment and continuation.
        Private Shared Function ApprovalLines(source As System.String) As System.String()
            Dim lines = source.Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf).
                Replace(Microsoft.VisualBasic.vbCr, Microsoft.VisualBasic.vbLf).
                Split(Microsoft.VisualBasic.ChrW(10))
            Dim start As System.Int32 = 0
            While start < lines.Length AndAlso lines(start).Trim(" "c, Microsoft.VisualBasic.ChrW(9)).Length = 0
                start += 1
            End While
            Dim result As New System.Collections.Generic.List(Of System.String)()
            For i As System.Int32 = start To lines.Length - 1
                Dim line = lines(i).TrimStart(" "c, Microsoft.VisualBasic.ChrW(9))
                If result.Count = 1 AndAlso line.Length = 0 AndAlso
                   System.String.Equals(result(0), "Option Explicit", System.StringComparison.OrdinalIgnoreCase) Then Continue For
                result.Add(line)
            Next
            Return result.ToArray()
        End Function

        Private Shared Sub CheckInstalledSource(expected As System.String, installed As System.String)
            If System.String.Equals(expected, installed, System.StringComparison.Ordinal) Then Return
            Dim requested = ApprovalLines(expected)
            Dim actual = ApprovalLines(installed)
            If requested.SequenceEqual(actual, System.StringComparer.Ordinal) Then Return
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_VBA", "Installed source differs from approved source")
            Throw New System.OperationCanceledException("Excel changed the VBA source. The approved code could not be verified and did not run.")
        End Sub

        ' Capture identity before the approval dialog. Only the two scalar names
        ' cross Application.Run. Excel objects remain on their original STA.
        Private NotInheritable Class VbaDestination
            Friend ReadOnly Sheet As Microsoft.Office.Interop.Excel.Worksheet
            Friend ReadOnly Book As Microsoft.Office.Interop.Excel.Workbook
            Friend ReadOnly BookName As System.String
            Friend ReadOnly SheetName As System.String

            Friend Sub New(target As Microsoft.Office.Interop.Excel.Worksheet)
                Sheet = target
                Book = DirectCast(target.Parent, Microsoft.Office.Interop.Excel.Workbook)
                BookName = Book.Name
                SheetName = Sheet.Name
                If System.String.IsNullOrEmpty(BookName) OrElse System.String.IsNullOrEmpty(SheetName) Then
                    Throw New System.InvalidOperationException("Excel did not identify the target workbook and sheet.")
                End If
            End Sub

            Friend Function Unchanged() As System.Boolean
                Return SameExcelObject(Sheet.Parent, Book) AndAlso
                    System.String.Equals(Book.Name, BookName, System.StringComparison.Ordinal) AndAlso
                    System.String.Equals(Sheet.Name, SheetName, System.StringComparison.Ordinal)
            End Function
        End Class

        ' Application.Run resolves a string in the context of the active sheet.
        ' A workbook qualifier must not double as a sheet name in that context.
        ' Include hidden sheets and chart sheets, regardless of Excel's language.
        Private Shared Function ConflictsWithSheet(book As Microsoft.Office.Interop.Excel.Workbook,
                                                    qualifier As System.String) As System.Boolean
            For Each sheet As System.Object In book.Sheets
                If System.String.Equals(CStr(Member(sheet, "Name")), qualifier, System.StringComparison.OrdinalIgnoreCase) Then Return True
            Next
            Return False
        End Function

        Private Shared Sub CloseTemporary(app As Microsoft.Office.Interop.Excel.Application,
                                          ByRef scratch As Microsoft.Office.Interop.Excel.Workbook,
                                          failure As System.String, attempted As System.Boolean)
            If scratch Is Nothing Then Return
            Dim closing = scratch
            scratch = Nothing
            Try
                closing.Close(SaveChanges:=False)
                For Each book As Microsoft.Office.Interop.Excel.Workbook In app.Workbooks
                    If SameExcelObject(book, closing) Then Throw New System.InvalidOperationException("Close cancelled.")
                Next
            Catch ex As System.Exception
                LogStage("closing temporary workbook", ex)
                Throw New System.InvalidOperationException("Check Excel. The temporary VBA workbook may still be open. Close it without saving." &
                    If(failure.Length > 0, " " & failure, If(attempted, " Check the target for changes before retrying.", "")), ex)
            End Try
        End Sub

        Private Shared Function InvokeProcedure(app As Microsoft.Office.Interop.Excel.Application,
                                                scratch As Microsoft.Office.Interop.Excel.Workbook,
                                                components As System.Object, destination As VbaDestination,
                                                validate As System.Action, ByRef stepName As System.String,
                                                Optional body As System.String = Nothing,
                                                Optional beforeRun As System.Action = Nothing) As System.String
            Dim probe = body Is Nothing
            Dim name = "Inky" & System.Guid.NewGuid().ToString("N").Substring(0, 16)
            Dim component As System.Object = Nothing
            Dim completed As System.Boolean = False
            Try
                stepName = "checking the target worksheet"
                validate()
                stepName = "adding a temporary VBA module (VBComponents.Add)"
                ' vbext_ct_StdModule. Late binding avoids introducing a second Office version dependency.
                component = Microsoft.VisualBasic.Interaction.CallByName(components, "Add", Microsoft.VisualBasic.CallType.Method, 1)
                stepName = "reading the temporary VBA module (CodeModule)"
                Dim moduleCode = Member(component, "CodeModule")
                Dim prefix = ModuleText(moduleCode).Trim()
                If prefix.Length > 0 AndAlso Not System.String.Equals(prefix, "Option Explicit", System.StringComparison.OrdinalIgnoreCase) Then
                    Throw New System.InvalidOperationException("Excel did not create an empty VBA module.")
                End If
                ' Run may coerce object arguments to values. Resolve target in Excel,
                ' without interpolating user-provided names into code or using a
                ' different active sheet if lookup fails. Use the same entry for
                ' the fixed test and the approved body.
                Dim bookArg = name & "Book"
                Dim sheetArg = name & "Sheet"
                Dim header = "Public Function " & name & "(ByVal " & bookArg & " As String, ByVal " & sheetArg & " As String) As String"
                Dim source = System.String.Join(Microsoft.VisualBasic.vbCrLf, {
                    header, "    Dim target As Excel.Worksheet", "    On Error GoTo InkyTargetError",
                    "    Set target = Application.Workbooks.Item(" & bookArg & ").Worksheets.Item(" & sheetArg & ")",
                    "    If target.Parent Is ThisWorkbook Then GoTo InkyTargetError",
                    "    If Not (target.Parent Is Application.ActiveWorkbook) Then GoTo InkyTargetError",
                    "    If Not (target Is Application.ActiveSheet) Then GoTo InkyTargetError",
                    "    If StrComp(target.Parent.Name, " & bookArg & ", vbBinaryCompare) <> 0 Then GoTo InkyTargetError",
                    "    If StrComp(target.Name, " & sheetArg & ", vbBinaryCompare) <> 0 Then GoTo InkyTargetError",
                    "    On Error GoTo InkyFailure",
                    If(probe, "    " & name & " = CStr(6 * 7)", body & Microsoft.VisualBasic.vbCrLf & "    " & name & " = """ & name & """"),
                    "    Exit Function", "InkyTargetError:", "    " & name & " = ""target unavailable""",
                    "    Exit Function", "InkyFailure:", "    " & name & " = ""error "" & CStr(Err.Number)", "End Function"})
                If prefix.Length = 0 Then source = "Option Explicit" & Microsoft.VisualBasic.vbCrLf & source
                stepName = "writing the temporary VBA module (CodeModule.AddFromString)"
                Microsoft.VisualBasic.Interaction.CallByName(moduleCode, "AddFromString", Microsoft.VisualBasic.CallType.Method, source)
                stepName = "verifying the temporary VBA module"
                Dim installed = ModuleText(moduleCode)
                If installed.Length = 0 Then Throw New System.InvalidOperationException("Excel did not load the VBA module.")
                ' One interactive approval. Never ask the user to approve a second
                ' version of the module or run a different body after that approval.
                If Not probe Then
                    Dim expected = If(prefix.Length = 0, "", prefix & Microsoft.VisualBasic.vbCrLf) & source
                    CheckInstalledSource(expected, installed)
                End If
                stepName = "verifying the temporary macro address"
                validate()
                Dim qualifier = scratch.Name
                If System.String.IsNullOrEmpty(qualifier) OrElse Not SameExcelObject(app.Workbooks.Item(qualifier), scratch) OrElse
                   ConflictsWithSheet(destination.Book, qualifier) Then
                    Throw New System.InvalidOperationException("Excel cannot uniquely identify the temporary macro workbook.")
                End If
                Dim macro = "'" & qualifier.Replace("'", "''") & "'!" & CStr(Member(component, "Name")) & "." & name
                If Not System.String.Equals(ModuleText(moduleCode), installed, System.StringComparison.Ordinal) Then
                    Throw New System.InvalidOperationException("The VBA code changed during review.")
                End If
                If probe Then
                    stepName = ProbeStep
                Else
                    stepName = "preparing to run the approved VBA code"
                    beforeRun()
                End If
                Dim result = TryCast(app.Run(macro, destination.BookName, destination.SheetName), System.String)
                If probe Then stepName = "checking the VBA test result"
                If System.String.Equals(result, "target unavailable", System.StringComparison.Ordinal) Then
                    Throw New System.OperationCanceledException("VBA started but could not verify the original workbook and worksheet. No proposed code ran.")
                End If
                If Not probe AndAlso Not System.String.Equals(result, name, System.StringComparison.Ordinal) Then
                    Dim detail = If(result IsNot Nothing AndAlso System.Text.RegularExpressions.Regex.IsMatch(result, "\Aerror -?[0-9]{1,11}\z"), " (" & result & ")", "")
                    Throw New System.InvalidOperationException("Excel did not confirm completion" & detail & ".")
                End If
                completed = True
                Return result
            Finally
                If component IsNot Nothing Then
                    Try
                        Microsoft.VisualBasic.Interaction.CallByName(components, "Remove", Microsoft.VisualBasic.CallType.Method, component)
                    Catch cleanup As System.Exception
                        Const removal As System.String = "removing the temporary VBA module (VBComponents.Remove)"
                        If completed Then
                            stepName = removal
                            Throw
                        End If
                        ' Preserve the original failure. RunSession still closes the unsaved workbook.
                        LogStage(removal, cleanup)
                    End Try
                End If
            End Try
        End Function

        ' No body is accepted in the settings self-test. The same probe must also
        ' succeed immediately before each approved program in its new VBA project.
        Friend Shared Sub Test(window As Microsoft.Office.Interop.Excel.Window, target As Microsoft.Office.Interop.Excel.Worksheet,
                               current As System.Func(Of System.Boolean))
            RunSession(window, New VbaDestination(target), current, Nothing, Nothing)
        End Sub

        Friend Shared Sub ReviewAndRun(window As Microsoft.Office.Interop.Excel.Window, target As Microsoft.Office.Interop.Excel.Worksheet,
                                       current As System.Func(Of System.Boolean), proposal As System.String,
                                       review As System.Func(Of System.String, System.String),
                                       beforeRun As System.Action)
            If Global.SharedLibrary.SharedLibrary.SharedMethods.IsHeadlessExecution OrElse _running OrElse
                review Is Nothing OrElse beforeRun Is Nothing OrElse Not current() Then
                Throw New System.InvalidOperationException("VBA requires interactive approval for the original worksheet.")
            End If
            Dim destination As New VbaDestination(target)
            Dim approved = review(ChatActions.CheckVbaBody(proposal))
            If approved Is Nothing Then Throw New System.OperationCanceledException("VBA cancelled. No code ran.")
            RunSession(window, destination, current, ChatActions.CheckVbaBody(approved), beforeRun)
        End Sub

        Private Shared Sub RunSession(window As Microsoft.Office.Interop.Excel.Window, destination As VbaDestination,
                                      current As System.Func(Of System.Boolean), body As System.String,
                                      beforeRun As System.Action)
            If _running Then Throw New System.InvalidOperationException("Another Excel VBA operation is running.")
            Dim target = destination.Sheet
            Dim app = target.Application
            Dim original = destination.Book
            Dim validate As System.Action =
                Sub()
                    If Global.SharedLibrary.SharedLibrary.SharedMethods.IsHeadlessExecution OrElse Not current() OrElse
                       Not SameExcelWindow(app.ActiveWindow, window) OrElse Not SameExcelObject(window.ActiveSheet, target) OrElse
                       Not SameExcelObject(app.ActiveWorkbook, original) OrElse window.SelectedSheets.Count <> 1 Then
                        Throw New System.InvalidOperationException("Return to the original Excel window and ungroup the worksheets.")
                    End If
                    If Not destination.Unchanged() Then
                        Throw New System.InvalidOperationException("The target workbook or worksheet changed. Please request a new proposal.")
                    End If
                    If body IsNot Nothing AndAlso (original.ReadOnly OrElse target.ProtectContents) Then
                        Throw New System.InvalidOperationException("Open a writable workbook and an unprotected target sheet.")
                    End If
                End Sub
            validate()
            Dim scratch As Microsoft.Office.Interop.Excel.Workbook = Nothing
            Dim attempted As System.Boolean = False
            Dim stepName As System.String = "creating a temporary workbook"
            Dim failure As System.String = ""
            _running = True
            Try
                Try
                    ' Use a regular new workbook. The single-sheet template can give
                    ' the workbook a sheet-style name, especially after Excel starts.
                    ' Allocate only an unambiguous name, before any project access.
                    Dim reserved As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
                    Dim sheetCount = original.Sheets.Count
                    Do
                        stepName = "creating a temporary workbook"
                        scratch = app.Workbooks.Add()
                        If SameExcelObject(scratch, original) Then
                            scratch = Nothing
                            Throw New System.InvalidOperationException("Excel did not create a separate workbook.")
                        End If
                        stepName = "returning to the original window"
                        If Not SameExcelObject(app.ActiveWorkbook, scratch) AndAlso Not SameExcelObject(app.ActiveWorkbook, original) Then
                            Throw New System.InvalidOperationException("Excel switched to another workbook.")
                        End If
                        window.Activate()
                        validate()
                        stepName = "resolving the temporary workbook name"
                        Dim qualifier = scratch.Name
                        If Not ConflictsWithSheet(original, qualifier) Then Exit Do
                        Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_VBA", "Temporary workbook name matches a target sheet")
                        If Not reserved.Add(qualifier) OrElse reserved.Count > sheetCount Then
                            Throw New System.InvalidOperationException("Excel did not provide a distinct name for the temporary workbook.")
                        End If
                        CloseTemporary(app, scratch, "", False)
                        validate()
                    Loop
                    ' Project access and macro execution are independent. Check the actual
                    ' temporary project, not a registry value or the customer's workbook.
                    stepName = ProjectStep
                    Dim project = Member(scratch, "VBProject")
                    If project Is Nothing Then Throw New System.InvalidOperationException("Excel returned no VBA project.")
                    stepName = ComponentsStep
                    Dim components = Member(project, "VBComponents")
                    If components Is Nothing Then Throw New System.InvalidOperationException("Excel returned no VBA modules.")
                    If InvokeProcedure(app, scratch, components, destination, validate, stepName) <> "42" Then
                        Throw New System.InvalidOperationException("The VBA self-test returned an unexpected result.")
                    End If
                    If body Is Nothing Then Return
                    InvokeProcedure(app, scratch, components, destination, validate, stepName, body,
                        Sub()
                            beforeRun()
                            stepName = "running the approved VBA code"
                            attempted = True
                        End Sub)
                Catch ex As System.OperationCanceledException
                    Throw
                Catch ex As System.Exception
                    LogStage(stepName, ex)
                    failure = FailureText(stepName, ex, attempted)
                    Throw New System.InvalidOperationException(failure, ex)
                Finally
                    CloseTemporary(app, scratch, failure, attempted)
                End Try
            Finally
                _running = False
            End Try
        End Sub
    End Class
End Class

Partial Public Class frmAIChat
    ' Per live Chat window. A transcript or a saved preference cannot re-enable VBA.
    Private ReadOnly _vbaSwitch As New System.Windows.Forms.CheckBox With {
        .Text = "VBA (Excel Chat only)", .AutoSize = True, .UseMnemonic = False}
    Private ReadOnly _vbaStatus As New System.Windows.Forms.Label With {
        .AutoSize = True, .MaximumSize = New System.Drawing.Size(310, 0), .Visible = False, .UseMnemonic = False}
    Private _vbaFailed As System.Boolean
    Private _vbaGrant As System.Object
    Private _changingVba As System.Boolean

    Private Sub VbaStatus(message As System.String, Optional failed As System.Boolean = False)
        _vbaFailed = failed
        _vbaStatus.Text = message
        _vbaStatus.ForeColor = If(failed, System.Drawing.Color.Firebrick, System.Drawing.SystemColors.ControlText)
        _vbaStatus.Visible = message.Length > 0
        _conversation.Refresh()
    End Sub

    Private Const VbaWarning As System.String =
        "VBA runs with your permissions. It can change other workbooks, access files and send data outside Excel. " &
        "Selection does not limit VBA. Run only code you understand and trust. There is no reliable Undo."

    Private Sub ChangeVbaMode()
        If _changingVba OrElse ChatLifetimeEnded Then Return
        _changingVba = True
        _vbaGrant = Nothing
        Try
            If Not _vbaSwitch.Checked Then
                VbaStatus("")
                Return
            End If
            _vbaSwitch.Enabled = False
            If Global.SharedLibrary.SharedLibrary.SharedMethods.IsHeadlessExecution OrElse Not btnSend.Enabled Then
                Throw New System.OperationCanceledException("VBA requires an idle, interactive chat.")
            End If
            Dim window = ExcelRequestWindow()
            Dim turn As New ThisAddIn.ChatTurn(Globals.ThisAddIn.Application, window, False)
            Using owner = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_conversation.DialogOwner)
                If Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(
                    VbaWarning & System.Environment.NewLine & System.Environment.NewLine &
                    "Red Ink needs permission to run macros and to access the VBA project object model. " &
                    "Project access applies to Excel as a whole. Red Ink will not change your security settings. " &
                    "It will create and run a fixed test in a temporary workbook, then close it without saving. " &
                    "Each proposed program needs separate approval. Excel security policies remain in effect.",
                    "Cancel", "Test and enable", "Red Ink — VBA for this Excel Chat") <> 2 Then
                    Throw New System.OperationCanceledException("Test cancelled. VBA remains off.")
                End If
            End Using
            VbaStatus("Testing VBA…")
            Dim current As System.Func(Of System.Boolean) =
                Function() Not ChatLifetimeEnded AndAlso _vbaSwitch.Checked AndAlso btnSend.Enabled AndAlso turn.Current(True)
            ThisAddIn.ChatVba.Test(window, turn.Target, current)
            If Not current() Then Throw New System.OperationCanceledException("The Excel window changed. VBA remains off.")
            _vbaGrant = New System.Object()
            VbaStatus("Test passed. VBA needs your approval each time. No reliable Undo.")
        Catch ex As System.OperationCanceledException
            If Not ChatLifetimeEnded Then VbaStatus(ex.Message)
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_VBA_TEST", ThisAddIn.ChatVba.DiagnosticCode(ex))
            If Not ChatLifetimeEnded Then
                Dim message = If(TypeOf ex Is System.InvalidOperationException, ex.Message,
                    "Check the active Excel window and worksheet (" & ThisAddIn.ChatVba.DiagnosticCode(ex) & ").")
                ' Keep Excel's own description local to the settings panel. It can
                ' contain file names, so do not copy it to the log or chat history.
                Dim excelError = TryCast(ex.GetBaseException(), System.Runtime.InteropServices.COMException)
                If excelError IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(excelError.Message) Then
                    Dim detail = excelError.Message.Trim()
                    If detail.Length > 400 Then detail = detail.Substring(0, 400) & "…"
                    message &= System.Environment.NewLine & "Excel: " & detail
                End If
                VbaStatus("Test failed. VBA is off for this chat. " & message, True)
            End If
        Finally
            If Not ChatLifetimeEnded Then
                _vbaSwitch.Checked = _vbaGrant IsNot Nothing
                _vbaSwitch.Enabled = btnSend.Enabled OrElse _vbaSwitch.Checked
                _conversation.Refresh()
            End If
            _changingVba = False
        End Try
    End Sub

    Private Shared ReadOnly VbaAccent As System.Drawing.Color = System.Drawing.Color.FromArgb(174, 24, 36)
    Private Shared ReadOnly VbaInk As System.Drawing.Color = System.Drawing.SystemColors.ControlText
    Private Shared ReadOnly VbaMuted As System.Drawing.Color = System.Drawing.Color.FromArgb(100, 101, 107)

    Private Shared Function VbaReviewButton(caption As System.String, primary As System.Boolean,
                                            scale As System.Double) As System.Windows.Forms.Button
        Dim padX = CInt(5 * scale) + 2
        Dim padY = CInt(2 * scale) + 2
        Dim button As New System.Windows.Forms.Button With {
            .Text = caption, .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
            .MinimumSize = New System.Drawing.Size(CInt(92 * scale), CInt(34 * scale)),
            .Padding = New System.Windows.Forms.Padding(padX, padY, padX, padY),
            .Margin = New System.Windows.Forms.Padding(0, 0, If(primary, CInt(8 * scale), 0), 0)}
        If Not System.Windows.Forms.SystemInformation.HighContrast Then
            button.FlatStyle = System.Windows.Forms.FlatStyle.Flat
            button.UseVisualStyleBackColor = False
            button.BackColor = If(primary, VbaAccent, System.Drawing.SystemColors.Control)
            button.ForeColor = If(primary, System.Drawing.Color.White, VbaInk)
            button.FlatAppearance.BorderColor = If(primary, VbaAccent, System.Drawing.Color.FromArgb(207, 207, 211))
            button.FlatAppearance.MouseOverBackColor = If(primary, System.Drawing.Color.FromArgb(149, 20, 31), System.Drawing.SystemColors.ControlLight)
        End If
        Return button
    End Function

    Private Shared Sub DrawVbaTab(sender As System.Object, e As System.Windows.Forms.DrawItemEventArgs)
        Dim tabs = DirectCast(sender, System.Windows.Forms.TabControl)
        If e.Index < 0 OrElse e.Index >= tabs.TabCount Then Return
        Dim active = tabs.SelectedIndex = e.Index
        Dim box = e.Bounds
        Using background As New System.Drawing.SolidBrush(tabs.TabPages(e.Index).BackColor)
            e.Graphics.FillRectangle(background, box)
        End Using
        System.Windows.Forms.TextRenderer.DrawText(e.Graphics, tabs.TabPages(e.Index).Text, tabs.Font, box,
            If(active, VbaAccent, VbaMuted), System.Windows.Forms.TextFormatFlags.HorizontalCenter Or
            System.Windows.Forms.TextFormatFlags.VerticalCenter Or System.Windows.Forms.TextFormatFlags.NoPrefix)
        If active Then
            Dim stripe = System.Math.Max(2, box.Height \ 12)
            Using accent As New System.Drawing.SolidBrush(VbaAccent)
                e.Graphics.FillRectangle(accent, box.Left, box.Bottom - stripe, box.Width, stripe)
            End Using
        End If
        e.DrawFocusRectangle()
    End Sub

    Private Shared Sub RenderVbaExplanation(view As System.Windows.Forms.RichTextBox, purpose As System.String)
        ' Receive the original Markdown after the private action block was removed.
        ' The shared renderer formats emphasis, lists and inline code without a browser.
        Try
            view.Rtf = Global.SharedLibrary.SharedLibrary.MarkdownToRtfConverter.Convert(purpose)
            If System.String.IsNullOrWhiteSpace(view.Text) Then Throw New System.IO.InvalidDataException()
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_VBA_PREVIEW", ThisAddIn.ChatVba.DiagnosticCode(ex))
            view.Text = "Formatting unavailable. Original explanation follows." & System.Environment.NewLine &
                System.Environment.NewLine & purpose
        End Try
        view.Select(0, 0)
        view.ScrollToCaret()
    End Sub

    Private Function ReviewVbaCode(destination As System.String, purpose As System.String, code As System.String) As System.String
        If ChatLifetimeEnded OrElse Global.SharedLibrary.SharedLibrary.SharedMethods.IsHeadlessExecution Then Return Nothing
        Using owner = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_conversation.DialogOwner),
              ui As New System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Regular),
              strong As New System.Drawing.Font(ui, System.Drawing.FontStyle.Bold),
              mono As New System.Drawing.Font("Consolas", 10.5F, System.Drawing.FontStyle.Regular),
              dialog As New System.Windows.Forms.Form()
            Dim parentWindow = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
            Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(dialog)
            dialog.Text = "Red Ink — Review VBA code"
            dialog.StartPosition = If(parentWindow Is Nothing, System.Windows.Forms.FormStartPosition.CenterScreen, System.Windows.Forms.FormStartPosition.CenterParent)
            dialog.TopMost = parentWindow Is Nothing
            dialog.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi
            dialog.Font = ui
            dialog.MinimizeBox = False
            dialog.ShowInTaskbar = False
            Dim screen = If(parentWindow Is Nothing, System.Windows.Forms.Screen.FromPoint(System.Windows.Forms.Cursor.Position),
                            System.Windows.Forms.Screen.FromHandle(parentWindow.Handle))
            Dim bounds = screen.WorkingArea
            Dim scale = System.Math.Max(0.8R, System.Windows.Forms.TextRenderer.MeasureText("Ag", ui).Height / 16.0R)
            Dim gap = CInt(10 * scale)
            Dim inset = CInt(16 * scale)
            Dim outer = CInt(20 * scale)
            Dim maximumWidth = System.Math.Max(1, bounds.Width - outer * 2)
            Dim maximumHeight = System.Math.Max(1, bounds.Height - outer * 2)
            dialog.MinimumSize = New System.Drawing.Size(System.Math.Min(CInt(540 * scale), maximumWidth),
                System.Math.Min(CInt(460 * scale), maximumHeight))
            dialog.Size = New System.Drawing.Size(System.Math.Min(CInt(860 * scale), maximumWidth),
                System.Math.Min(CInt(660 * scale), maximumHeight))
            Dim highContrast = System.Windows.Forms.SystemInformation.HighContrast
            ' Use the same system dialog surface as the shared Red Ink forms.
            Dim paper = If(highContrast, System.Drawing.SystemColors.Window, System.Drawing.SystemColors.Control)
            Dim ink = If(highContrast, System.Drawing.SystemColors.WindowText, VbaInk)
            Dim accent = If(highContrast, ink, VbaAccent)
            dialog.BackColor = paper
            dialog.ForeColor = ink

            Dim layout As New System.Windows.Forms.TableLayoutPanel With {
                .Dock = System.Windows.Forms.DockStyle.Fill, .ColumnCount = 1, .RowCount = 4,
                .Padding = New System.Windows.Forms.Padding(outer, inset, outer, outer)}
            layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
            layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
            layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
            layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
            layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
            dialog.Controls.Add(layout)
            Dim warning As New System.Windows.Forms.Label With {
                .Text = VbaWarning & " Running clears earlier Red Ink undo steps for the target sheet.",
                .ForeColor = accent, .BackColor = paper,
                .AutoSize = True, .UseMnemonic = False, .Dock = System.Windows.Forms.DockStyle.Fill,
                .Margin = System.Windows.Forms.Padding.Empty, .Padding = New System.Windows.Forms.Padding(inset, gap, inset, gap)}
            Dim target As New System.Windows.Forms.Label With {
                .Text = "Target worksheet: " & destination, .UseMnemonic = False, .Font = strong,
                .AutoSize = True, .Dock = System.Windows.Forms.DockStyle.Fill, .Margin = New System.Windows.Forms.Padding(0, gap, 0, gap)}
            layout.Controls.Add(warning, 0, 0)
            layout.Controls.Add(target, 0, 1)

            Dim tabs As New System.Windows.Forms.TabControl With {
                .Dock = System.Windows.Forms.DockStyle.Fill, .Margin = System.Windows.Forms.Padding.Empty,
                .TabIndex = 0, .AccessibleName = "VBA review", .Font = ui}
            If Not highContrast Then
                tabs.SizeMode = System.Windows.Forms.TabSizeMode.Fixed
                tabs.ItemSize = New System.Drawing.Size(CInt(126 * scale), CInt(36 * scale))
                tabs.DrawMode = System.Windows.Forms.TabDrawMode.OwnerDrawFixed
                AddHandler tabs.DrawItem, AddressOf DrawVbaTab
            End If
            Dim explanationPage As New System.Windows.Forms.TabPage("Explanation") With {
                .UseVisualStyleBackColor = False, .BackColor = paper, .Padding = New System.Windows.Forms.Padding(inset)}
            Dim codePage As New System.Windows.Forms.TabPage("Code") With {
                .UseVisualStyleBackColor = False, .BackColor = paper, .Padding = New System.Windows.Forms.Padding(inset)}
            tabs.TabPages.Add(explanationPage)
            tabs.TabPages.Add(codePage)
            layout.Controls.Add(tabs, 0, 2)
            Dim explanation As New System.Windows.Forms.RichTextBox With {
                .ReadOnly = True, .DetectUrls = False, .BorderStyle = System.Windows.Forms.BorderStyle.None,
                .Dock = System.Windows.Forms.DockStyle.Fill, .BackColor = paper, .ForeColor = ink, .WordWrap = True,
                .ScrollBars = System.Windows.Forms.RichTextBoxScrollBars.Vertical, .AccessibleName = "Explanation"}
            Dim editedNotice As New System.Windows.Forms.Label With {
                .Text = "The code has been edited. This explanation describes the original proposal.",
                .Dock = System.Windows.Forms.DockStyle.Top, .AutoSize = True, .Visible = False, .ForeColor = accent,
                .UseMnemonic = False, .Padding = New System.Windows.Forms.Padding(0, 0, 0, gap)}
            explanationPage.Controls.Add(explanation)
            explanationPage.Controls.Add(editedNotice)
            RenderVbaExplanation(explanation, purpose)

            Const instruction As System.String = "Review or edit the code. The variable target refers to the worksheet above."
            Dim hint As New System.Windows.Forms.Label With {
                .Text = instruction, .UseMnemonic = False, .ForeColor = If(highContrast, ink, VbaMuted),
                .Dock = System.Windows.Forms.DockStyle.Top, .AutoSize = True, .Padding = New System.Windows.Forms.Padding(0, 0, 0, gap)}
            Dim editor As New System.Windows.Forms.TextBox With {
                .Dock = System.Windows.Forms.DockStyle.Fill, .Font = mono, .AccessibleName = "VBA code",
                .Multiline = True, .WordWrap = False, .AcceptsTab = False, .AcceptsReturn = True,
                .ScrollBars = System.Windows.Forms.ScrollBars.Both, .BorderStyle = System.Windows.Forms.BorderStyle.None,
                .BackColor = paper, .ForeColor = ink, .MaxLength = 65535, .Text = code}
            codePage.Controls.Add(editor)
            codePage.Controls.Add(hint)
            editor.Select(0, 0)
            tabs.SelectedTab = explanationPage

            Dim buttons As New System.Windows.Forms.FlowLayoutPanel With {
                .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
                .Dock = System.Windows.Forms.DockStyle.Fill, .TabIndex = 1,
                .FlowDirection = System.Windows.Forms.FlowDirection.LeftToRight, .WrapContents = False,
                .Margin = New System.Windows.Forms.Padding(0, gap, 0, 0)}
            Dim run = VbaReviewButton("Run Code", True, scale)
            Dim cancel = VbaReviewButton("Cancel", False, scale)
            run.TabIndex = 0
            cancel.TabIndex = 1
            cancel.DialogResult = System.Windows.Forms.DialogResult.Cancel
            buttons.Controls.Add(run)
            buttons.Controls.Add(cancel)
            layout.Controls.Add(buttons, 0, 3)
            dialog.CancelButton = cancel
            dialog.ActiveControl = tabs
            Dim approved As System.String = Nothing
            AddHandler editor.TextChanged,
                Sub()
                    Dim edited = editor.Text
                    run.Enabled = Not System.String.IsNullOrWhiteSpace(edited)
                    hint.Text = instruction
                    hint.ForeColor = If(highContrast, ink, VbaMuted)
                    editedNotice.Visible = Not System.String.Equals(edited, code, System.StringComparison.Ordinal)
                End Sub
            ' No default Run button. Enter in the editor must only insert a line.
            AddHandler run.Click,
                Sub()
                    If ChatLifetimeEnded Then
                        dialog.DialogResult = System.Windows.Forms.DialogResult.Cancel
                        Return
                    End If
                    Try
                        approved = ThisAddIn.ChatActions.CheckVbaBody(editor.Text)
                    Catch ex As System.InvalidOperationException
                        tabs.SelectedTab = codePage
                        hint.Text = ex.Message
                        hint.ForeColor = accent
                        editor.Focus()
                        Return
                    End Try
                    dialog.DialogResult = System.Windows.Forms.DialogResult.OK
                End Sub
            If parentWindow Is Nothing Then
                AddHandler dialog.Shown, Sub() Global.SharedLibrary.SharedLibrary.SharedMethods.ForceDialogToForeground(dialog)
            End If
            If dialog.ShowDialog(parentWindow) <> System.Windows.Forms.DialogResult.OK OrElse ChatLifetimeEnded Then Return Nothing
            Return approved
        End Using
    End Function

    Private Sub ApplyChatVba(turn As ThisAddIn.ChatTurn, proposal As System.String, purpose As System.String)
        Dim wasTop = Me.TopMost
        Try
            Me.TopMost = False
            Dim current As System.Func(Of System.Boolean) =
                Function()
                    If ChatLifetimeEnded OrElse turn.Objects Is Nothing OrElse turn.Objects.VbaAllowed Is Nothing OrElse
                        Not turn.Objects.VbaAllowed() Then Return False
                    turn.ValidateInputs()
                    Return True
                End Function
            Dim book = DirectCast(turn.Target.Parent, Microsoft.Office.Interop.Excel.Workbook)
            If book.ReadOnly OrElse turn.Target.ProtectContents Then
                AppendSystemError("VBA needs a writable workbook and an unprotected target sheet. No code ran.")
                Return
            End If
            Dim destination = book.Name & " / " & turn.Target.Name
            ThisAddIn.ChatVba.ReviewAndRun(ExcelRequestWindow(), turn.Target, current, proposal,
                Function(code) ReviewVbaCode(destination, purpose, code),
                Sub()
                    Globals.ThisAddIn.StartChatVba(turn.Target)
                    _pendingExcelTurn = Nothing
                End Sub)
            AppendSystemMessage("Excel completed the approved VBA program for " & destination & ". Red Ink Undo is unavailable for VBA.")
        Catch ex As System.OperationCanceledException
            AppendSystemMessage(ex.Message)
        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then
                _vbaSwitch.Checked = False
                VbaStatus("VBA is off for this chat. " & ex.Message & " Use this switch to repeat the test.", True)
                AppendSystemError(ex.Message)
            End If
        Finally
            If Not ChatLifetimeEnded Then Me.TopMost = wasTop
        End Try
    End Sub
End Class
