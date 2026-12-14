' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ExplicitSubAgentTaskRegistry.vb
'
' Purpose:
'   Tracks explicitly identified logical sub-agent tasks within one tooling run.
'   It tracks bounded execution attempts for one logical sub-agent task. A failed
'   attempt may be retried under the SAME exact task id; completion and exhausted
'   retry budgets are terminal.
'
' Identity contract:
'   - Task identity comes ONLY from an explicit caller-supplied SubAgentTaskId.
'   - No prompt, filename, path, agent-input, anchor, or semantic similarity is
'     used to infer whether two sub-agent calls are the same task.
'   - The same logical sub-agent task must reuse the same SubAgentTaskId.
'   - A genuinely new independent sub-agent task must use a new SubAgentTaskId.
'
' Scope:
'   This registry guards sub-agent INVOCATIONS. Per-operation retry state inside
'   an agent remains handled separately by ExplicitOperationRegistry.
'
' Lifecycle:
'       Active attempt
'         |
'         +--> Completed
'         +--> RetryableFailure --> Active next attempt
'         +--> TerminalUnresolved / TerminalBlocked (retry budget exhausted)
'
'   Runner-internal continuation retries do not consume another logical attempt.
'   Parent retries do consume the bounded per-task attempt budget.
'
'
' Architecture:
'   - Surface: ExplicitSubAgentTaskRecord, ExplicitSubAgentTaskRegistry (VB implementation).
'   - Entry points/helpers: ExportRecords, ImportRecords, IsTerminal.
' =============================================================================

Option Strict On
Option Explicit On

Imports System
Imports System.Collections.Generic
Imports Newtonsoft.Json.Linq

Namespace Agents

    Public Enum ExplicitSubAgentTaskStatus
        Active = 0
        RetryableFailure = 1
        Completed = 2
        TerminalUnresolved = 3
        TerminalBlocked = 4
    End Enum

    Public NotInheritable Class ExplicitSubAgentTaskRecord
        Public Property TaskId As String = ""
        Public Property AgentName As String = ""
        Public Property Status As ExplicitSubAgentTaskStatus =
            ExplicitSubAgentTaskStatus.Active
        Public Property OpenStepsJson As System.String = ""
        Public Property OriginalOutputsJson As System.String = ""
        Public Property TerminalReason As String = ""
        Public Property AttemptCount As System.Int32 = 0
        Public Property UpdatedUtc As DateTime = System.DateTime.UtcNow
    End Class

    Public NotInheritable Class ExplicitSubAgentTaskRegistry

        Public Const MaxAttemptsPerTask As System.Int32 = 3

        Private ReadOnly _records As New Dictionary(Of String, ExplicitSubAgentTaskRecord)(
            System.StringComparer.Ordinal)
        Private ReadOnly _syncRoot As New Object()

        Public Function ExportRecords() As System.Collections.Generic.List(Of ExplicitSubAgentTaskRecord)
            SyncLock _syncRoot
                Dim result As New System.Collections.Generic.List(Of ExplicitSubAgentTaskRecord)()
                For Each source As ExplicitSubAgentTaskRecord In _records.Values
                    If source Is Nothing Then Continue For
                    result.Add(New ExplicitSubAgentTaskRecord With {
                        .TaskId = source.TaskId,
                        .AgentName = source.AgentName,
                        .Status = source.Status,
                        .OpenStepsJson = source.OpenStepsJson,
                        .OriginalOutputsJson = source.OriginalOutputsJson,
                        .TerminalReason = source.TerminalReason,
                        .AttemptCount = source.AttemptCount,
                        .UpdatedUtc = source.UpdatedUtc
                    })
                Next
                Return result
            End SyncLock
        End Function

        Public Sub ImportRecords(records As System.Collections.Generic.IEnumerable(Of ExplicitSubAgentTaskRecord))
            If records Is Nothing Then Return

            SyncLock _syncRoot
                For Each source As ExplicitSubAgentTaskRecord In records
                    If source Is Nothing Then Continue For
                    Dim taskId As String = If(source.TaskId, "").Trim()
                    If taskId = "" Then Continue For

                    _records(BuildKey(source.AgentName, taskId)) =
                        New ExplicitSubAgentTaskRecord With {
                            .TaskId = taskId,
                            .AgentName = If(source.AgentName, "").Trim(),
                            .Status = source.Status,
                            .OpenStepsJson = If(source.OpenStepsJson, ""),
                            .OriginalOutputsJson = source.OriginalOutputsJson,
                            .TerminalReason = If(source.TerminalReason, ""),
                            .AttemptCount = System.Math.Max(0, source.AttemptCount),
                            .UpdatedUtc = source.UpdatedUtc
                        }
                Next
            End SyncLock
        End Sub

        Public Function TerminalOutputs(agentName As System.String, taskId As System.String) As System.String
            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing
                If Not _records.TryGetValue(BuildKey(agentName, taskId), record) OrElse record Is Nothing OrElse
                   Not System.String.Equals(record.AgentName, agentName, System.StringComparison.OrdinalIgnoreCase) OrElse
                   Not System.String.IsNullOrEmpty(record.OpenStepsJson) OrElse Not IsTerminal(agentName, taskId) Then Return ""
                Return If(record.OriginalOutputsJson, "")
            End SyncLock
        End Function

        Public Function IsTerminal(agentName As String, taskId As String) As Boolean
            Dim key As String = BuildKey(agentName, taskId)
            If key = "" Then Return False

            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing
                If Not _records.TryGetValue(key, record) OrElse record Is Nothing Then
                    Return False
                End If

                Return record.Status = ExplicitSubAgentTaskStatus.Completed OrElse
                       record.Status = ExplicitSubAgentTaskStatus.TerminalUnresolved OrElse
                       record.Status = ExplicitSubAgentTaskStatus.TerminalBlocked
            End SyncLock
        End Function

        Public Function TryBegin(agentName As String, taskId As String, Optional allowActiveContinuation As Boolean = False,
                                 Optional expectedOutputs As System.String = "") As Boolean
            Dim key As String = BuildKey(agentName, taskId)
            If key = "" Then Return False

            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing
                If Not _records.TryGetValue(key, record) OrElse record Is Nothing Then
                    _records(key) =
                        New ExplicitSubAgentTaskRecord With {
                            .TaskId = If(taskId, "").Trim(),
                            .AgentName = If(agentName, "").Trim(),
                            .Status = ExplicitSubAgentTaskStatus.Active,
                            .OriginalOutputsJson = expectedOutputs,
                            .AttemptCount = 1,
                            .UpdatedUtc = System.DateTime.UtcNow
                        }
                    Return True
                End If

                If record.Status = ExplicitSubAgentTaskStatus.Active AndAlso allowActiveContinuation Then
                    ' SubAgentRunner owns its internal continuation retry. It is still
                    ' part of the same parent-level logical attempt and consumes no new slot.
                    record.UpdatedUtc = System.DateTime.UtcNow
                    Return True
                End If

                If record.Status = ExplicitSubAgentTaskStatus.RetryableFailure AndAlso
                   record.AttemptCount < MaxAttemptsPerTask Then

                    If Not System.String.Equals(record.OriginalOutputsJson, expectedOutputs, System.StringComparison.Ordinal) Then
                        ' A changed delegation cannot prove that a later rejection concerns the original slots.
                        record.OriginalOutputsJson = ""
                    End If
                    record.Status = ExplicitSubAgentTaskStatus.Active
                    record.AttemptCount += 1
                    record.TerminalReason = ""
                    record.UpdatedUtc = System.DateTime.UtcNow
                    Return True
                End If

                Return False
            End SyncLock
        End Function

        Public Function IsRetryable(agentName As String, taskId As String) As Boolean
            Dim key As String = BuildKey(agentName, taskId)
            If key = "" Then Return False

            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing
                If Not _records.TryGetValue(key, record) OrElse record Is Nothing Then Return False
                Return record.Status = ExplicitSubAgentTaskStatus.RetryableFailure AndAlso
                       record.AttemptCount < MaxAttemptsPerTask
            End SyncLock
        End Function

        Public Function GetRemainingAttempts(agentName As String, taskId As String) As System.Int32
            Dim key As String = BuildKey(agentName, taskId)
            If key = "" Then Return 0

            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing
                If Not _records.TryGetValue(key, record) OrElse record Is Nothing Then Return MaxAttemptsPerTask
                If record.Status = ExplicitSubAgentTaskStatus.Completed OrElse
                   record.Status = ExplicitSubAgentTaskStatus.TerminalUnresolved OrElse
                   record.Status = ExplicitSubAgentTaskStatus.TerminalBlocked Then Return 0
                Return System.Math.Max(0, MaxAttemptsPerTask - record.AttemptCount)
            End SyncLock
        End Function

        Public Sub MarkActive(agentName As String, taskId As String)
            Dim key As String = BuildKey(agentName, taskId)
            If key = "" Then Return

            SyncLock _syncRoot
                If Not _records.ContainsKey(key) Then
                    _records(key) =
                        New ExplicitSubAgentTaskRecord With {
                            .TaskId = If(taskId, "").Trim(),
                            .AgentName = If(agentName, "").Trim(),
                            .Status = ExplicitSubAgentTaskStatus.Active,
                            .AttemptCount = 1,
                            .UpdatedUtc = System.DateTime.UtcNow
                        }
                End If
            End SyncLock
        End Sub

        ' Observe only the explicit delegated outcome contract, never arbitrary nested domain data.
        Public Sub RecordReturnedWork(agentName As System.String, taskId As System.String,
                                      result As Newtonsoft.Json.Linq.JToken, proof As ExplicitOperationRegistry)
            Dim entries = SubAgentRuntimeHardening.DeclaredOpenOperations(result)
            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing
                If Not _records.TryGetValue(BuildKey(agentName, taskId), record) Then
                    If System.String.IsNullOrWhiteSpace(taskId) Then Return
                    MarkActive(agentName, taskId)
                    record = _records(BuildKey(agentName, taskId))
                End If
                Dim remaining As New Newtonsoft.Json.Linq.JArray()
                If Not System.String.IsNullOrEmpty(record.OpenStepsJson) Then
                    For Each previous As Newtonsoft.Json.Linq.JObject In Newtonsoft.Json.Linq.JArray.Parse(record.OpenStepsJson)
                        Dim id = previous.Value(Of System.String)("id")
                        Dim stepId = previous.Value(Of System.String)("step_id")
                        If proof IsNot Nothing AndAlso Not System.String.IsNullOrEmpty(stepId) AndAlso
                           Not System.String.IsNullOrEmpty(id) AndAlso proof.IsSucceeded(id, stepId) Then Continue For
                        remaining.Add(previous.DeepClone())
                    Next
                End If
                Dim oldOccurrences As New System.Collections.Generic.Dictionary(Of System.String, System.Int32)(System.StringComparer.Ordinal)
                For Each pending In remaining
                    Dim identity = pending.ToString(Newtonsoft.Json.Formatting.None)
                    Dim count As System.Int32
                    oldOccurrences.TryGetValue(identity, count)
                    oldOccurrences(identity) = count + 1
                Next
                Dim knownSteps As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
                Dim retryable As System.Boolean = False
                If entries IsNot Nothing Then
                    For Each entry As Newtonsoft.Json.Linq.JToken In entries
                        Dim item = TryCast(entry, Newtonsoft.Json.Linq.JObject)
                        Dim id As System.String = "", stepId As System.String = ""
                        If item IsNot Nothing Then
                            If item("id") IsNot Nothing AndAlso item("id").Type = Newtonsoft.Json.Linq.JTokenType.String Then id = item("id").ToString()
                            If item("step_id") IsNot Nothing AndAlso item("step_id").Type = Newtonsoft.Json.Linq.JTokenType.String Then stepId = item("step_id").ToString()
                            If id.Length > 0 AndAlso stepId.Length > 0 AndAlso item("retryable") IsNot Nothing AndAlso
                               item("retryable").Type = Newtonsoft.Json.Linq.JTokenType.Boolean AndAlso CBool(item("retryable")) Then retryable = True
                        End If
                        Dim key As New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("id", id), New Newtonsoft.Json.Linq.JProperty("step_id", stepId))
                        Dim identity = key.ToString(Newtonsoft.Json.Formatting.None)
                        If id.Length > 0 AndAlso stepId.Length > 0 AndAlso Not knownSteps.Add(identity) Then Continue For
                        Dim count As System.Int32
                        If oldOccurrences.TryGetValue(identity, count) AndAlso count > 0 Then
                            oldOccurrences(identity) = count - 1
                        Else
                            remaining.Add(key)
                        End If
                    Next
                End If
                If remaining.Count = 0 Then
                    record.OpenStepsJson = ""
                    MarkCompleted(agentName, taskId)
                Else
                    record.OpenStepsJson = remaining.ToString(Newtonsoft.Json.Formatting.None)
                    MarkUnresolved(agentName, taskId, "delegated_steps_open", forceTerminal:=Not retryable)
                End If
            End SyncLock
        End Sub

        Public Function OpenTaskCounts() As Newtonsoft.Json.Linq.JArray
            Dim tasks As New Newtonsoft.Json.Linq.JArray()
            SyncLock _syncRoot
                For Each record As ExplicitSubAgentTaskRecord In _records.Values
                    If System.String.IsNullOrEmpty(record.OpenStepsJson) Then Continue For
                    tasks.Add(New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("agent", record.AgentName),
                        New Newtonsoft.Json.Linq.JProperty("task_id", record.TaskId),
                        New Newtonsoft.Json.Linq.JProperty("remaining", Newtonsoft.Json.Linq.JArray.Parse(record.OpenStepsJson).Count)))
                Next
            End SyncLock
            Return tasks
        End Function

        Public Function HasRequiredDisclosures(footer As System.String, visibleText As System.String) As System.Boolean
            Dim openTasks = OpenTaskCounts()
            If openTasks.Count = 0 Then Return True
            Dim obj = Newtonsoft.Json.Linq.JObject.Parse(footer)
            Dim reason = obj("reason")
            If reason Is Nothing OrElse reason.Type <> Newtonsoft.Json.Linq.JTokenType.String OrElse reason.ToString() <> "partial_result" Then Return False
            Dim entries = TryCast(obj("delegated_limitations"), Newtonsoft.Json.Linq.JArray)
            If entries Is Nothing Then Return False
            For Each task As Newtonsoft.Json.Linq.JObject In openTasks
                Dim disclosed As System.Boolean = False
                For Each token As Newtonsoft.Json.Linq.JToken In entries
                    Dim entry = TryCast(token, Newtonsoft.Json.Linq.JObject)
                    If entry Is Nothing OrElse Not Newtonsoft.Json.Linq.JToken.DeepEquals(entry("agent"), task("agent")) OrElse
                       Not Newtonsoft.Json.Linq.JToken.DeepEquals(entry("task_id"), task("task_id")) OrElse
                       Not Newtonsoft.Json.Linq.JToken.DeepEquals(entry("remaining"), task("remaining")) Then Continue For
                    Dim sentence = entry("text")
                    If sentence IsNot Nothing AndAlso sentence.Type = Newtonsoft.Json.Linq.JTokenType.String AndAlso
                       Not System.String.IsNullOrWhiteSpace(sentence.ToString()) AndAlso visibleText.Contains(sentence.ToString().Trim()) Then
                        disclosed = True
                        Exit For
                    End If
                Next
                If Not disclosed Then Return False
            Next
            Return True
        End Function

        Public Sub MarkCompleted(agentName As String, taskId As String)
            SetTerminal(
                agentName,
                taskId,
                ExplicitSubAgentTaskStatus.Completed,
                "")
        End Sub

        Public Sub MarkUnresolved(agentName As String,
                                  taskId As String,
                                  reason As String,
                                  Optional forceTerminal As Boolean = False)
            SetFailure(
                agentName,
                taskId,
                ExplicitSubAgentTaskStatus.TerminalUnresolved,
                reason,
                forceTerminal)
        End Sub

        Public Sub MarkBlocked(agentName As String,
                               taskId As String,
                               reason As String,
                               Optional forceTerminal As Boolean = False)
            SetFailure(
                agentName,
                taskId,
                ExplicitSubAgentTaskStatus.TerminalBlocked,
                reason,
                forceTerminal)
        End Sub

        Private Sub SetFailure(agentName As String,
                               taskId As String,
                               exhaustedStatus As ExplicitSubAgentTaskStatus,
                               reason As String,
                               forceTerminal As Boolean)
            Dim key As String = BuildKey(agentName, taskId)
            If key = "" Then Return

            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing
                If Not _records.TryGetValue(key, record) OrElse record Is Nothing Then
                    record =
                        New ExplicitSubAgentTaskRecord With {
                            .TaskId = If(taskId, "").Trim(),
                            .AgentName = If(agentName, "").Trim(),
                            .Status = ExplicitSubAgentTaskStatus.Active,
                            .AttemptCount = 1
                        }
                    _records(key) = record
                End If

                If record.Status = ExplicitSubAgentTaskStatus.Completed OrElse
                   record.Status = ExplicitSubAgentTaskStatus.TerminalUnresolved OrElse
                   record.Status = ExplicitSubAgentTaskStatus.TerminalBlocked Then Return

                If forceTerminal OrElse record.AttemptCount >= MaxAttemptsPerTask Then
                    record.Status = exhaustedStatus
                Else
                    record.Status = ExplicitSubAgentTaskStatus.RetryableFailure
                End If

                record.TerminalReason = If(reason, "")
                record.UpdatedUtc = System.DateTime.UtcNow
            End SyncLock
        End Sub

        Private Sub SetTerminal(
            agentName As String,
            taskId As String,
            status As ExplicitSubAgentTaskStatus,
            reason As String)

            Dim key As String = BuildKey(agentName, taskId)
            If key = "" Then Return

            SyncLock _syncRoot
                Dim record As ExplicitSubAgentTaskRecord = Nothing

                If Not _records.TryGetValue(key, record) OrElse record Is Nothing Then
                    record =
                        New ExplicitSubAgentTaskRecord With {
                            .TaskId = If(taskId, "").Trim(),
                            .AgentName = If(agentName, "").Trim()
                        }

                    _records(key) = record
                End If

                ' True terminal state is monotonic. Retryable failures are handled by SetFailure.
                If record.Status = ExplicitSubAgentTaskStatus.Completed OrElse
                   record.Status = ExplicitSubAgentTaskStatus.TerminalUnresolved OrElse
                   record.Status = ExplicitSubAgentTaskStatus.TerminalBlocked Then
                    Return
                End If

                record.Status = status
                record.TerminalReason = If(reason, "")
                record.UpdatedUtc = System.DateTime.UtcNow
            End SyncLock
        End Sub

        Private Shared Function BuildKey(agentName As String, taskId As String) As String
            Dim id As String = If(taskId, "").Trim()
            If id = "" Then Return ""

            ' subagent_task_id is the complete opaque identity of the delegated task.
            ' Agent name is metadata only and must not create another identity dimension.
            Return id
        End Function

    End Class

End Namespace
