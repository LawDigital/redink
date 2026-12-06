' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: SharedMethods.OfficeStartup.vb
' Purpose: Evaluate normal Office configuration and licensing without interrupting host startup.
' Architecture: An attempt-local notification policy preserves the original decision and isolates the
'   candidate context until the host receives a successful result. Unattended tools use their own policy.
' =============================================================================
Option Strict On
Option Explicit On
Namespace SharedLibrary
    Partial Public Class SharedMethods
        Private Shared ReadOnly officeAttempt As New System.Threading.AsyncLocal(Of OfficeStartupAttempt)()

        Public NotInheritable Class OfficeStartupSession
            Friend RecordedCount As System.Int32 = -1

            Public Function Check(version As System.String, interactiveSetup As System.Boolean,
                                  token As System.Threading.CancellationToken) As OfficeStartupAttempt
                Dim attempt As New OfficeStartupAttempt(Me, version, interactiveSetup)
                Dim previous = officeAttempt.Value
                officeAttempt.Value = attempt
                Try
                    token.ThrowIfCancellationRequested()
                    Dim candidate As SharedContext.ISharedContext = attempt.Context
                    InitializeConfigCore(candidate, True, True, Nothing)
                    token.ThrowIfCancellationRequested()
                    attempt.Ready = candidate.INIloaded AndAlso Not candidate.GPTSetupError AndAlso Not attempt.NeedsSetup
                Catch ex As System.OperationCanceledException When token.IsCancellationRequested
                    Throw
                Catch ex As System.Exception
                    attempt.Note(ex.Message)
                Finally
                    officeAttempt.Value = previous
                End Try
                If Not attempt.Ready AndAlso attempt.InteractionRequested Then attempt.NeedsSetup = True
                If Not attempt.Ready AndAlso Not attempt.ConfigurationSaved AndAlso attempt.Reason.Length = 0 Then attempt.Note("Red Ink could not complete license or configuration validation.")
                Return attempt
            End Function
        End Class

        Public NotInheritable Class OfficeStartupAttempt
            Friend ReadOnly Session As OfficeStartupSession
            Friend ReadOnly Interactive As System.Boolean
            Friend InteractionRequested As System.Boolean
            Public ReadOnly Context As SharedContext.ISharedContext
            Public Property Ready As System.Boolean
            Public Property ActivationMessage As System.String
            Public Property ConfigurationSaved As System.Boolean
            Public Property NeedsSetup As System.Boolean
            Public Property Reason As System.String = System.String.Empty

            Friend Sub New(owner As OfficeStartupSession, version As System.String, interactiveSetup As System.Boolean)
                Session = owner
                Interactive = interactiveSetup
                Context = New SharedContext With {.RDV = version, .GPTSetupError = True}
            End Sub

            Friend Sub Note(message As System.String)
                ' Keep the actionable first paragraph. Detailed activation dialogs can contain credentials and identifiers below it.
                Dim clean = If(message, System.String.Empty).Trim().Replace(vbCrLf, vbLf)
                Dim boundary = clean.IndexOf(vbLf & vbLf, System.StringComparison.Ordinal)
                If boundary >= 0 Then clean = clean.Substring(0, boundary)
                If clean.Length > 800 Then clean = clean.Substring(0, 800)
                If clean.Length = 0 OrElse Reason.IndexOf(clean, System.StringComparison.Ordinal) >= 0 Then Return
                Reason = If(Reason.Length = 0, clean, Reason & System.Environment.NewLine & clean)
            End Sub
        End Class

        Friend Shared Function CaptureOfficeStartupNotice(message As System.String, Optional requiresSetup As System.Boolean = False) As System.Boolean
            Dim attempt = officeAttempt.Value
            If attempt Is Nothing OrElse IsHeadlessExecution Then Return False
            If attempt.Interactive Then
                If requiresSetup Then attempt.InteractionRequested = True
                Return False
            End If
            attempt.Note(message)
            If requiresSetup Then attempt.NeedsSetup = True
            Return True
        End Function

        Private Shared Sub ReportActivationSuccess(message As System.String, title As System.String)
            Dim attempt = officeAttempt.Value
            If attempt IsNot Nothing AndAlso Not IsHeadlessExecution Then
                attempt.ActivationMessage = message
                Return
            End If
            ShowCustomMessageBox(message, title)
        End Sub

        Private Shared Sub RecordOfficeLicenseStart()
            Dim attempt = officeAttempt.Value
            If attempt Is Nothing Then
                IncrementStartupCounter()
            ElseIf attempt.Session.RecordedCount < 0 Then
                IncrementStartupCounter()
                attempt.Session.RecordedCount = GetStartupCount()
            End If
        End Sub

        Private Shared Sub ReportOfficeLicenseDenial()
            Dim attempt = officeAttempt.Value
            If attempt IsNot Nothing AndAlso Not IsHeadlessExecution Then
                If attempt.Reason.Length = 0 Then attempt.Note("Red Ink could not validate the license.")
                attempt.Note(StandardSupportContactMessage)
                Return
            End If
            ShowCustomMessageBox($"{AN} disabled due to invalid or expired license.")
        End Sub
    End Class
End Namespace
