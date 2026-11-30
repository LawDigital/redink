' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: LesedienstHost.vb
' Purpose: P18 W415 Lesedienst inside Ask Inky: released folders, outbound connection to the Helper.
' Notes: The path jail and the file operations live in RedInk.Lesedienst.Core (shared with the Mac app).
'        Ask Inky never opens a port; it polls the Helper with its own device credential.
' =============================================================================
Friend NotInheritable Class LesedienstHost
    Private Sub New()
    End Sub

    Private Shared ReadOnly Gate As New Object()
    Private Shared store As RedInk.Lesedienst.GrantStore
    Private Shared audit As RedInk.Lesedienst.LocalAudit
    Private Shared client As RedInk.Lesedienst.LesedienstClient
    Private Shared currentKey As String = ""
    Friend Shared Event StateChanged()

    ' P18 W418: sharing with other people. The helper sends the share list of this device; the owner can confirm a
    ' share the administration prepared, remove a share, or switch off access by others completely. Operations for
    ' another person carry "viaShare" and are refused here at once when the share is not active on this device.
    Private Shared allowOthers As Boolean = True
    Private Shared ReadOnly approvedIds As New System.Collections.Generic.HashSet(Of String)()
    Private Shared ReadOnly refusedIds As New System.Collections.Generic.HashSet(Of String)()

    Private Shared Function SharingState() As System.Text.Json.Nodes.JsonObject
        SyncLock Gate
            Dim approved As New System.Text.Json.Nodes.JsonArray()
            For Each id As String In approvedIds : approved.Add(id) : Next
            Dim refused As New System.Text.Json.Nodes.JsonArray()
            For Each id As String In refusedIds : refused.Add(id) : Next
            Return New System.Text.Json.Nodes.JsonObject From {
                {"version", 1}, {"allowOthers", allowOthers}, {"approved", approved}, {"refused", refused}}
        End SyncLock
    End Function

    Private Shared Function CurrentShares() As System.Collections.Generic.List(Of System.Text.Json.Nodes.JsonObject)
        Dim out As New System.Collections.Generic.List(Of System.Text.Json.Nodes.JsonObject)()
        Dim c = client
        If c Is Nothing Then Return out
        For Each node In c.Shares
            Dim item = TryCast(node, System.Text.Json.Nodes.JsonObject)
            If item IsNot Nothing Then out.Add(item)
        Next
        Return out
    End Function

    Private Shared Function Str(o As System.Text.Json.Nodes.JsonObject, key As String) As String
        Try
            Dim v = o(key)
            Return If(v Is Nothing, "", v.GetValue(Of String)())
        Catch
            Return ""
        End Try
    End Function

    Private Shared Function SharedGuard(request As System.Text.Json.Nodes.JsonObject) As System.Text.Json.Nodes.JsonObject
        Dim id As String = Str(request, "viaShare")
        Dim refuse As String = ""
        SyncLock Gate
            If Not allowOthers Then
                refuse = "LOCAL_SHARING_OFF"
            ElseIf id.Length = 0 OrElse refusedIds.Contains(id) Then
                refuse = "SHARE_REMOVED_ON_DEVICE"
            End If
        End SyncLock
        If refuse.Length = 0 Then
            Dim active As Boolean = CurrentShares().Any(Function(s) Str(s, "id") = id AndAlso Str(s, "state") = "ACTIVE")
            If Not active Then refuse = "SHARE_REMOVED_ON_DEVICE"
        End If
        If refuse.Length = 0 Then Return Nothing
        ClientLog.Write("lesedienst.shared.refused")
        Return New System.Text.Json.Nodes.JsonObject From {
            {"ok", False}, {"code", refuse}, {"message", "The owner of this PC does not allow this access (any more)."}}
    End Function

    Private Shared Sub OnShares()
        ' Decisions are kept until the helper's share list shows them (refused gone, approved ACTIVE).
        Dim shares = CurrentShares()
        SyncLock Gate
            refusedIds.RemoveWhere(Function(id) Not shares.Any(Function(s) Str(s, "id") = id))
            approvedIds.RemoveWhere(Function(id) shares.Any(Function(s) Str(s, "id") = id AndAlso Str(s, "state") = "ACTIVE") OrElse Not shares.Any(Function(s) Str(s, "id") = id))
        End SyncLock
        RaiseEvent StateChanged()
    End Sub

    Friend Shared Sub ApproveShare(id As String)
        If String.IsNullOrEmpty(id) Then Return
        SyncLock Gate
            refusedIds.Remove(id)
            approvedIds.Add(id)
        End SyncLock
        ClientLog.Write("lesedienst.share.approved")
    End Sub

    Friend Shared Sub RefuseShare(id As String)
        If String.IsNullOrEmpty(id) Then Return
        SyncLock Gate
            approvedIds.Remove(id)
            refusedIds.Add(id)
        End SyncLock
        ClientLog.Write("lesedienst.share.refused")
    End Sub

    Private Shared Function Folders() As RedInk.Lesedienst.GrantStore
        SyncLock Gate
            If store Is Nothing Then
                store = New RedInk.Lesedienst.GrantStore(StoragePaths.Root)
                audit = New RedInk.Lesedienst.LocalAudit(StoragePaths.Root)
            End If
            Return store
        End SyncLock
    End Function

    Friend Shared Function Roots() As System.Collections.Generic.IReadOnlyList(Of RedInk.Lesedienst.GrantedRoot)
        Return Folders().Roots
    End Function

    ''' <summary>Starts, restarts or stops the connection to match the current settings.</summary>
    Friend Shared Sub Apply(config As ClientConfig)
        Dim registered As Boolean = config IsNot Nothing AndAlso Not String.IsNullOrEmpty(config.UserId) AndAlso Not String.IsNullOrEmpty(config.DeviceTokenProtected)
        Dim wanted As Boolean = registered AndAlso config.LesedienstEnabled AndAlso Folders().Roots.Count > 0
        Dim key As String = If(wanted, config.HelperUrl & "|" & config.UserId & "|" & config.DeviceTokenProtected & "|" & config.ApiKeyProtected, "")
        SyncLock Gate
            allowOthers = config Is Nothing OrElse config.LesedienstAllowOthers
            If key = currentKey AndAlso (client IsNot Nothing) = wanted Then Return
            If client IsNot Nothing Then
                RemoveHandler client.StateChanged, AddressOf OnClientState
                RemoveHandler client.SharesChanged, AddressOf OnShares
                client.Dispose()
                client = Nothing
            End If
            currentKey = key
            If wanted Then
                Dim tokenProtected As String = config.DeviceTokenProtected
                Dim apiKey As String = ""
                Try
                    apiKey = ConfigStore.Reveal(config.ApiKeyProtected)
                Catch ex As System.Exception
                    ClientLog.Write("lesedienst.apikey.unreadable", ex)
                End Try
                Dim connection As New RedInk.Lesedienst.LesedienstConnection With {
                    .HelperUrl = config.HelperUrl, .UserId = config.UserId,
                    .DeviceToken = Function() ConfigStore.Reveal(tokenProtected), .ApiKey = apiKey}
                client = New RedInk.Lesedienst.LesedienstClient(connection, AddressOf Roots, AddressOf WriteAudit)
                client.SharingState = AddressOf SharingState
                client.SharedGuard = AddressOf SharedGuard
                AddHandler client.StateChanged, AddressOf OnClientState
                AddHandler client.SharesChanged, AddressOf OnShares
                client.Start()
                ClientLog.Write("lesedienst.started")
            Else
                ClientLog.Write("lesedienst.stopped")
            End If
        End SyncLock
        RaiseEvent StateChanged()
    End Sub

    Friend Shared Sub [Stop]()
        SyncLock Gate
            If client IsNot Nothing Then
                RemoveHandler client.StateChanged, AddressOf OnClientState
                RemoveHandler client.SharesChanged, AddressOf OnShares
                client.Dispose()
                client = Nothing
            End If
            currentKey = ""
        End SyncLock
    End Sub

    Private Shared Sub WriteAudit(id As String, request As System.Text.Json.Nodes.JsonObject, result As System.Text.Json.Nodes.JsonObject)
        audit?.Write(id, request, result)
    End Sub

    Private Shared Sub OnClientState()
        RaiseEvent StateChanged()
    End Sub

    ''' <summary>Opens the native Windows folder dialog and releases the chosen folder.</summary>
    Friend Shared Function AddFolder(owner As System.Windows.Forms.IWin32Window, writable As Boolean, language As String) As String
        Using dialog As New System.Windows.Forms.FolderBrowserDialog With {
            .Description = UiStrings.GetText("lesedienst.pickFolder", language), .UseDescriptionForTitle = True, .ShowNewFolderButton = True}
            If dialog.ShowDialog(owner) <> System.Windows.Forms.DialogResult.OK OrElse String.IsNullOrWhiteSpace(dialog.SelectedPath) Then Return ""
            Folders().Add(dialog.SelectedPath, writable)
            ClientLog.Write("lesedienst.folder.added")
            Return dialog.SelectedPath
        End Using
    End Function

    Friend Shared Sub RemoveFolder(id As String)
        If Folders().Remove(id) Then ClientLog.Write("lesedienst.folder.removed")
    End Sub

    Friend Shared Sub SetWritable(id As String, writable As Boolean)
        Folders().SetWritable(id, writable)
    End Sub

    ''' <summary>State for the settings page: folders with local path (shown only locally) and connection state.</summary>
    Friend Shared Function View(config As ClientConfig, language As String) As Object
        Dim state As String
        Dim detail As String = ""
        SyncLock Gate
            If client Is Nothing Then
                state = If(Folders().Roots.Count = 0, "noFolders", If(config IsNot Nothing AndAlso Not config.LesedienstEnabled, "off", "notSignedIn"))
            Else
                state = client.State
                detail = If(client.LastError, "")
            End If
        End SyncLock
        Dim items = Folders().Roots.Select(Function(r) New With {.id = r.Id, .label = r.Label, .path = r.LocalPath, .writable = r.Writable}).ToArray()
        ' P18 W418: who may use this PC besides the owner (from the helper), pending decisions shown as such.
        Dim refusedNow As String()
        Dim approvedNow As String()
        SyncLock Gate
            refusedNow = refusedIds.ToArray()
            approvedNow = approvedIds.ToArray()
        End SyncLock
        Dim shares = CurrentShares().Where(Function(s) Not refusedNow.Contains(Str(s, "id"))).Select(Function(s) New With {
            .id = Str(s, "id"), .name = Str(s, "name"), .kind = Str(s, "kind"), .mode = Str(s, "mode"),
            .state = If(approvedNow.Contains(Str(s, "id")), "ACTIVE", Str(s, "state")), .by = Str(s, "by")}).ToArray()
        Return New With {.enabled = config Is Nothing OrElse config.LesedienstEnabled, .state = state,
                         .stateText = UiStrings.GetText("lesedienst.state." & state, language), .detail = detail, .folders = items,
                         .allowOthers = config Is Nothing OrElse config.LesedienstAllowOthers, .shares = shares}
    End Function
End Class
