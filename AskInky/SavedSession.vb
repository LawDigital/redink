' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: SavedSession.vb
' Purpose: 2.1.28 (W1040 round 5, U1): the question window survives an update. Closing the window only hides it, so an unsent
'          question, the answers and the conversation were lost when the update ended Ask Inky.
' Architecture: written only when an update or an installer ends Ask Inky, read and deleted at the next program start (round 6,
'          N1), then only in memory until the question window is created. Dropped at sign-out, for another account and when it is
'          older than one day. Encrypted for this Windows user (DPAPI), like the credentials; never logged.
' Notes: Red Ink License; third-party attribution is embedded in LICENSE.txt.
' =============================================================================
Friend NotInheritable Class SavedTurn
    Public Property Question As String = ""
    Public Property Answer As String = ""
End Class

' 2.1.40 (BUG-19211): a question the Helper has accepted and whose answer has not arrived yet. Sending the same question again fetches
' this answer; everything else is a new question.
Friend NotInheritable Class PendingRun
    Public Property RunId As String = ""
    Public Property ThreadId As String = ""
    Public Property ConversationId As String = ""
    Public Property Question As String = ""
    Public Property Text As String = ""                 ' the selected text that was sent with it
    Public Property Choice As String = ""

    ' Model, thinking level and web search as sent, and for a follow-up question its conversation.
    Friend Shared Function ChoiceOf(settings As ClientConfig, followUpOf As String) As String
        Return System.Text.Json.JsonSerializer.Serialize(New String() {settings.Model, settings.ThinkingLevel, If(settings.WebSearch, "web", ""), followUpOf})
    End Function

    Friend Function Fits(question As String, text As String, choice As String) As Boolean
        Return RunId.Length > 0 AndAlso String.Equals(Me.Question, question, System.StringComparison.Ordinal) AndAlso
            String.Equals(Me.Text, text, System.StringComparison.Ordinal) AndAlso String.Equals(Me.Choice, choice, System.StringComparison.Ordinal)
    End Function
End Class

Friend NotInheritable Class SavedSession
    Public Property SavedUtc As System.DateTime = System.DateTime.MinValue
    Public Property Selection As String = ""
    Public Property Question As String = ""
    Public Property ConversationId As String = ""
    Public Property ThreadId As String = ""
    Public Property IncludeHistory As Boolean = True
    Public Property Displayed As Integer = -1
    Public Property Pending As PendingRun
    Public Property Turns As System.Collections.Generic.List(Of SavedTurn) = New System.Collections.Generic.List(Of SavedTurn)()

    Friend Shared ReadOnly Property DefaultPath As String
        Get
            Return System.IO.Path.Combine(StoragePaths.Root, "session.bin")
        End Get
    End Property

    ' Throws when it cannot be written: the caller then does not end Ask Inky.
    Friend Shared Sub Save(session As SavedSession, path As String)
        If String.IsNullOrWhiteSpace(session.Question) AndAlso session.Turns.Count = 0 AndAlso session.Selection.Length = 0 Then
            System.IO.File.Delete(path)
            Return
        End If
        session.SavedUtc = System.DateTime.UtcNow
        Dim temporary As String = path & ".part"
        Try
            System.IO.File.WriteAllText(temporary, ConfigStore.Protect(System.Text.Json.JsonSerializer.Serialize(session)))
            System.IO.File.Move(temporary, path, True)
        Catch
            Discard(path)                      ' also the part that was written
            Throw
        End Try
    End Sub

    ' Nothing = there is none, it is damaged or older than one day. The file is gone afterwards in every case.
    Friend Shared Function Take(path As String) As SavedSession
        Dim session As SavedSession = Nothing
        Try
            If Not System.IO.File.Exists(path) Then
                Discard(path)
                Return Nothing
            End If
            session = System.Text.Json.JsonSerializer.Deserialize(Of SavedSession)(ConfigStore.Reveal(System.IO.File.ReadAllText(path)))
        Catch ex As System.Exception
            ClientLog.Write("session.restore.failed", ex)
        End Try
        Discard(path)
        If session IsNot Nothing AndAlso (System.DateTime.UtcNow - session.SavedUtc).Duration() > System.TimeSpan.FromDays(1) Then Return Nothing
        Return session
    End Function

    ' The conversation belongs to the account that was signed in: gone after sign-out and for another person or server.
    ' A first sign-in (nobody was signed in before) and a new sign-in of the same person keep it.
    Friend Shared Function OtherAccount(before As ClientConfig, after As ClientConfig) As Boolean
        If If(before.UserId, "").Length = 0 AndAlso If(before.DeviceTokenProtected, "").Length = 0 AndAlso If(before.ApiKeyProtected, "").Length = 0 Then Return False
        If Not String.Equals(If(before.HelperUrl, "").TrimEnd("/"c), If(after.HelperUrl, "").TrimEnd("/"c), System.StringComparison.OrdinalIgnoreCase) Then Return True
        If Not String.Equals(If(before.UserId, ""), If(after.UserId, ""), System.StringComparison.OrdinalIgnoreCase) Then Return True
        If If(before.UserId, "").Length > 0 Then Return False
        If Not String.Equals(If(before.LicenseUser, ""), If(after.LicenseUser, ""), System.StringComparison.OrdinalIgnoreCase) Then Return True
        Try
            Return ConfigStore.Reveal(If(before.ApiKeyProtected, "")) <> ConfigStore.Reveal(If(after.ApiKeyProtected, ""))
        Catch ex As System.Exception
            ClientLog.Write("session.account.unknown", ex)
            Return True
        End Try
    End Function

    Friend Shared Sub Discard(path As String)
        For Each file As String In {path, path & ".part"}
            Try
                System.IO.File.Delete(file)
            Catch ex As System.IO.DirectoryNotFoundException      ' first start: no folder yet
            Catch ex As System.Exception
                ClientLog.Write("session.delete.failed", ex)
            End Try
        Next
    End Sub
End Class
