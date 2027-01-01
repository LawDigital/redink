' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.Pane.vb
' Purpose: Provides asynchronous task pane display and an instruction merge workflow.
'          Shows a custom pane, supplies a callback for post-pane text handling,
'          parses returned instruction text, applies instructions, and updates UI state.
'
' Architecture:
' - Partial class ThisAddIn: Excel add-in logic split across files.
' - Thread marshalling: Each public/Private procedure checks mainThreadControl.InvokeRequired;
'   if True, execution is marshalled to the UI thread via Invoke.
' - Pane display: ShowPaneAsync calls PaneManager.ShowMyPane with parameters and an
'   IntelligentMergeCallback delegate referencing HandleIntelligentMerge.
' - Callback chain: PaneManager triggers HandleIntelligentMerge, which ensures UI thread
'   and calls IntelligentMerge.
' - Instruction processing: IntelligentMerge parses text (ParseLLMResponse), applies
'   instructions (ApplyLLMInstructions with DoBubbles=True), notifies user
'   (ShowCustomMessageBox), and updates ribbon state (UpdateUndoButton).
' - External dependencies: PaneManager, ParseLLMResponse, ApplyLLMInstructions, ShowCustomMessageBox,
'   Globals.Ribbons.Ribbon1, IntelligentMergeCallback are assumed supplied elsewhere.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    ' The same read-only Excel notification as chat. A closed pane does not
    ' keep a workbook alive. Multiple windows can have pending requests.
    Private ReadOnly _freestyleReaders As New System.Collections.Generic.List(Of System.WeakReference(Of ChatTurn))()

    Private Function FreestyleOwner(sheet As Microsoft.Office.Interop.Excel.Worksheet) As ChatTurn
        Dim turn As New ChatTurn(Application, Application.ActiveWindow, captureCells:=False)
        If turn.Target IsNot sheet Then Throw New System.InvalidOperationException("Return to the worksheet where you started Freestyle.")
        _freestyleReaders.RemoveAll(Function(reference)
                                         Dim reader As ChatTurn = Nothing
                                         Return Not reference.TryGetTarget(reader)
                                     End Function)
        _freestyleReaders.Add(New System.WeakReference(Of ChatTurn)(turn))
        Return turn
    End Function

    Private Sub ObserveFreestyleChange(sheet As System.Object)
        For Each reference In _freestyleReaders
            Dim reader As ChatTurn = Nothing
            If reference.TryGetTarget(reader) Then reader.SheetChanged(sheet)
        Next
    End Sub

    Private Shared Function PreviewText(value As System.String) As System.String
        Return If(value, "").Replace(Microsoft.VisualBasic.vbCrLf, Microsoft.VisualBasic.vbLf).Replace(Microsoft.VisualBasic.vbCr, Microsoft.VisualBasic.vbLf).Trim()
    End Function

    Private Sub ReviewFreestyleActions(plan As ChatActions, description As System.String, turn As ChatTurn, pane As System.Boolean, Optional commentsOnly As System.Boolean = False)
        turn.ValidateInputs()
        If Not turn.Current(True) Then Throw New System.InvalidOperationException("Return to the original window and ungroup worksheets.")
        Dim rows As System.String = plan.Preview()
        Dim intro As System.String = "Edit and review changes to " & turn.Target.Name
        Dim suffix = If(System.String.IsNullOrWhiteSpace(description), "", Microsoft.VisualBasic.vbLf & Microsoft.VisualBasic.vbLf &
            "--- Explanation ---" & Microsoft.VisualBasic.vbLf & PreviewText(description))
        Dim body As System.String = rows & suffix
        Dim remark As System.String = "Edit the numbered lines above the explanation. Use 'text' or numbers with a decimal point. Apply all or select complete lines. Moves require the full plan."
        Dim retryText As System.String = Nothing
        Dim used As System.Boolean = False
        Dim apply As IntelligentMergeCallback =
            Sub(selection As System.String)
                Try
                    If used Then Throw New System.InvalidOperationException("This preview was already applied. Request a fresh preview for more changes.")
                    Dim edited = PreviewText(selection)
                    If suffix.Length > 0 AndAlso edited.EndsWith(suffix, System.StringComparison.Ordinal) Then edited = edited.Substring(0, edited.Length - suffix.Length)
                    Dim chosen = plan.SelectPreview(edited)
                    If commentsOnly Then chosen.RequireCommentsOnly()
                    turn.ValidateInputs()
                    If Not turn.Current(True) Then Throw New System.InvalidOperationException("Return to the original Excel window and worksheet.")
                    Dim receipt = chosen.Execute(Me, turn.Target, Function() turn.Current(True), scope:=turn.Objects)
                    used = True
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox(receipt)
                Catch ex As System.OperationCanceledException
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox(ex.Message)
                Catch ex As System.FormatException
                    retryText = selection
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Check the numbered lines. " & ex.Message)
                Catch ex As System.Exception
                    Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Excel stopped the operation. " & ex.Message)
                End Try
            End Sub
        If Not pane Then
            Dim choice = Global.SharedLibrary.SharedLibrary.SharedMethods.ShowEditableWindow(intro, body,
                remark, AN, NoRTF:=True, TransferToPane:=True, ReturnPlainText:=True, paneText:=Sub(text) body = text)
            If choice <> "Pane" Then
                If Not System.String.IsNullOrWhiteSpace(choice) Then apply.Invoke(choice)
                If retryText Is Nothing Then Return
                body = retryText
            End If
        End If
        SP_MergePrompt_Cached = ""
        ShowPaneAsync(intro, body, remark, AN, True, True, True, reviewCallback:=apply)
    End Sub


    ''' <summary>
    ''' Asynchronously shows the custom pane via PaneManager.ShowMyPane. Marshals to UI thread if required.
    ''' </summary>
    ''' <param name="introLine">Introductory line text.</param>
    ''' <param name="bodyText">Main body text displayed in pane.</param>
    ''' <param name="finalRemark">Final remark text.</param>
    ''' <param name="header">Pane header text.</param>
    ''' <param name="NoRtf">If True, disables RTF formatting.</param>
    ''' <param name="insertMarkdown">If True, interprets bodyText as Markdown.</param>
    ''' <param name="PreserveLiterals">If True, preserves literal content.</param>
    Private Async Sub ShowPaneAsync(
                          introLine As String,
                          bodyText As String,
                          finalRemark As String,
                          header As String,
                          Optional NoRtf As Boolean = False,
                          Optional insertMarkdown As Boolean = False,
                          Optional PreserveLiterals As Boolean = False,
                          <Global.System.Runtime.CompilerServices.CallerMemberNameAttribute()> Optional caller As System.String = "",
                          Optional reviewCallback As IntelligentMergeCallback = Nothing
                        )
        Try

            ' Ensure we're on the UI thread for the pane operation
            Dim result As String = ""
            Dim callback As IntelligentMergeCallback = If(reviewCallback, New IntelligentMergeCallback(AddressOf HandleIntelligentMerge))
            If mainThreadControl.InvokeRequired Then
                result = Await CType(mainThreadControl.Invoke(
                    New System.Func(Of System.Threading.Tasks.Task(Of System.String))(
                        Function() As System.Threading.Tasks.Task(Of System.String)
                            Return PaneManager.ShowMyPane(introLine, bodyText, finalRemark, header, NoRtf, insertMarkdown, callback, PreserveLiterals, office:="Excel", feature:=caller)
                        End Function
                    )
                ), System.Threading.Tasks.Task(Of System.String))
            Else
                result = Await PaneManager.ShowMyPane(introLine, bodyText, finalRemark, header, NoRtf, insertMarkdown, callback, PreserveLiterals, office:="Excel", feature:=caller)
            End If

        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error in ShowPaneAsync: " & ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' Callback wrapper for intelligent merge; ensures execution on UI thread then calls IntelligentMerge.
    ''' </summary>
    ''' <param name="selectedText">Text selected or produced for instruction parsing.</param>
    Private Sub HandleIntelligentMerge(selectedText As String)
        ' Ensure UI operations happen on the main thread
        If mainThreadControl.InvokeRequired Then
            mainThreadControl.Invoke(Sub() IntelligentMerge(selectedText))
        Else
            IntelligentMerge(selectedText)
        End If
    End Sub

    ''' <summary>
    ''' Parses instruction text, applies instructions, shows completion message, updates ribbon undo button. Marshals to UI thread if required.
    ''' </summary>
    ''' <param name="newtext">Raw instruction text returned from pane interaction.</param>
    Public Sub IntelligentMerge(newtext As System.String)
        If mainThreadControl.InvokeRequired Then
            mainThreadControl.Invoke(New System.Action(Sub() IntelligentMerge(newtext)))
            Return
        End If
        ApplyFreestyleSelection(newtext, Nothing)
    End Sub

    Private Sub ApplyFreestyleSelection(newtext As System.String, ByRef owner As ChatTurn)
        Try
            If owner IsNot Nothing Then owner.ValidateInputs()
            Dim turn As ChatTurn = owner
            ApplyLLMInstructions(ParseLLMResponse(newtext), True, If(turn Is Nothing, Nothing, turn.Target),
                                 current:=Function() turn Is Nothing OrElse turn.Current(True))
            If owner IsNot Nothing Then owner = FreestyleOwner(owner.Target)
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Excel changes applied.")
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Excel stopped the operation. " & ex.Message)
        End Try
    End Sub

End Class