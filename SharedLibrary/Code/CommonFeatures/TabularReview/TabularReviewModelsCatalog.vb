' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: TabularReviewModelsCatalog.vb
' Purpose:
'   Makes configured models available to Tabular Review operations.
'
' Architecture:
'   Loads model choices from the existing configuration and builds an invoker for the selected
'   model.
' =============================================================================

' Reuses the existing primary/secondary/alternate model configuration contract.
Option Explicit On
Option Strict On

Namespace Global.SharedLibrary.TabularReview
    Friend NotInheritable Class ReviewModelUnavailableException
        Inherits System.IO.IOException
        Public Sub New(message As System.String, cause As System.Exception)
            MyBase.New(message, cause)
        End Sub
    End Class

    Public NotInheritable Class ReviewModelChoice
        Public Property Key As System.String
        Public Property CharacterBudget As System.Int32 = 28000
        Public Property Label As System.String
        <Newtonsoft.Json.JsonIgnore>
        Public Property PrimaryNumber As System.Int32
        <Newtonsoft.Json.JsonIgnore>
        Public Property Secondary As System.Boolean
        <Newtonsoft.Json.JsonIgnore>
        Public Property Configuration As Global.SharedLibrary.SharedLibrary.ModelConfig
    End Class

    Public NotInheritable Class ReviewModelCatalog
        Private Sub New()
        End Sub

        Public Shared Function Load(context As Global.SharedLibrary.SharedLibrary.SharedContext.ISharedContext,
                                    Optional log As System.Action(Of System.String) = Nothing) As System.Collections.Generic.List(Of ReviewModelChoice)
            Dim result As New System.Collections.Generic.List(Of ReviewModelChoice)()
            For Each number As System.Int32 In Global.SharedLibrary.SharedLibrary.PrimaryModelManager.GetAvailableModels()
                result.Add(New ReviewModelChoice With {
                    .Key = "primary:" & number.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    .Label = Global.SharedLibrary.SharedLibrary.PrimaryModelManager.GetModelDisplayName(number), .PrimaryNumber = number
                })
            Next
            If result.Count = 0 Then result.Add(New ReviewModelChoice With {.Key = "current", .Label = "Current model — " & context.INI_Model})
            If context.INI_SecondAPI AndAlso Not System.String.IsNullOrWhiteSpace(context.INI_Model_2) Then
                result.Add(New ReviewModelChoice With {.Key = "secondary", .Label = "Secondary — " & context.INI_Model_2, .Secondary = True})
            End If
            If Not System.String.IsNullOrWhiteSpace(context.INI_AlternateModelPath) Then
                Try
                    Dim isolated As Global.SharedLibrary.SharedLibrary.SharedContext.ISharedContext = Global.SharedLibrary.SharedLibrary.SharedMethods.CreateIsolatedModelCallContext(context)
                    Dim path As System.String = Global.SharedLibrary.SharedLibrary.SharedMethods.ExpandEnvironmentVariables(context.INI_AlternateModelPath)
                    For Each config As Global.SharedLibrary.SharedLibrary.ModelConfig In Global.SharedLibrary.SharedLibrary.SharedMethods.LoadAlternativeModels(path, isolated)
                        Dim identity As System.String = System.String.Join(Microsoft.VisualBasic.Constants.vbLf, New System.String() {
                            If(config.ModelDescription, ""), If(config.Model, ""), If(config.Endpoint, ""), If(config.APICall, ""), If(config.Response, "")
                        })
                        Dim key As System.String = "alternate:" & ReviewContract.Digest(identity)
                        If result.Exists(Function(choice As ReviewModelChoice) choice.Key = key) Then Continue For
                        result.Add(New ReviewModelChoice With {
                            .Key = key, .Label = "Alternate — " & If(System.String.IsNullOrWhiteSpace(config.ModelDescription), config.Model, config.ModelDescription),
                            .Secondary = True, .Configuration = config
                        })
                    Next
                Catch ex As System.Exception
                    If log IsNot Nothing Then log("Alternate models could not be loaded: " & ex.Message)
                End Try
            End If
            For Each choice In result
                Dim tokenWindow As System.Int32 = 0
                Dim reserve As System.Int32 = If(choice.Secondary, context.INI_MaxOutputToken_2, context.INI_MaxOutputToken)
                If choice.Configuration IsNot Nothing Then
                    tokenWindow = choice.Configuration.ContextWindowTokens
                    reserve = choice.Configuration.MaxOutputToken
                ElseIf choice.PrimaryNumber > 0 Then
                    tokenWindow = Global.SharedLibrary.SharedLibrary.PrimaryModelManager.ReviewModelSetting(choice.PrimaryNumber, "ContextWindowTokens")
                    reserve = Global.SharedLibrary.SharedLibrary.PrimaryModelManager.ReviewModelSetting(choice.PrimaryNumber, "MaxOutputToken")
                End If
                Dim configured = context.INI_TextAnalyzeMaxSourceChars
                Dim limit As System.Int64 = If(configured >= 2048, configured, 28000)
                If tokenWindow > 0 Then
                    limit = System.Math.Min(limit, (CLng(tokenWindow) - System.Math.Max(512, reserve) - 256L) * 2L)
                Else
                    limit = System.Math.Min(limit, 28000L)
                End If
                choice.CharacterBudget = CInt(System.Math.Max(0L, limit))
            Next
            Return result
        End Function

        Public Shared Function CreateInvoker(context As Global.SharedLibrary.SharedLibrary.SharedContext.ISharedContext,
                                             choice As ReviewModelChoice) As System.Func(Of System.String, System.String, System.Threading.CancellationToken, System.Threading.Tasks.Task(Of System.String))
            If choice Is Nothing Then Throw New System.InvalidOperationException("Select an available model before generating an answer.")
            Dim isolated As Global.SharedLibrary.SharedLibrary.SharedContext.ISharedContext
            If choice.PrimaryNumber > 0 Then
                isolated = Global.SharedLibrary.SharedLibrary.PrimaryModelManager.CreateIsolatedPrimaryModelContext(context, choice.PrimaryNumber)
            Else
                isolated = Global.SharedLibrary.SharedLibrary.SharedMethods.CreateIsolatedModelCallContext(context)
            End If
            If choice.Configuration IsNot Nothing Then
                Dim invalid As System.Boolean = False
                Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyModelConfig(isolated, choice.Configuration, invalid)
                If invalid Then Throw New System.InvalidOperationException("The selected alternate model configuration is invalid.")
            End If
            Dim secondary As System.Boolean = choice.Secondary
            Return Async Function(systemPrompt As System.String, userPrompt As System.String, cancellation As System.Threading.CancellationToken)
                       Dim response As System.String
                       Try
                           response = Await Global.SharedLibrary.SharedLibrary.SharedMethods.RequestReviewTextAsync(isolated, systemPrompt, userPrompt,
                               If(secondary AndAlso isolated.INI_Timeout_2 > 0, isolated.INI_Timeout_2, isolated.INI_Timeout), secondary, cancellation).ConfigureAwait(False)
                           cancellation.ThrowIfCancellationRequested()
                           If System.String.IsNullOrWhiteSpace(response) Then Throw New System.IO.IOException("The model returned no response.")
                       Catch ex As System.OperationCanceledException When cancellation.IsCancellationRequested
                           Throw
                       Catch ex As System.Exception
                           Throw New ReviewModelUnavailableException(ex.Message, ex)
                       End Try
                       Return response
                   End Function
        End Function
    End Class
End Namespace
