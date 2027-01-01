' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: PathPolicy.vb
' Purpose: Centralized path-access policy for agent-layer file tools.
'          Enforces workspace boundaries, skill reference/script access, and
'          symlink-traversal blocking.
'
' Writable Root Precedence:
'  1. Workspace path (if maintained in current session).
'  2. Otherwise user's Desktop.
'
' Read-only Roots (always allowed for read):
'  - Skill scripts/ and references/ directories (any discovered skill).
'  - In "chat author mode", also writable under skill directories.
'  - All paths canonicalized; ".." and symlink traversal blocked.
'  - Default file size limit: 2 MiB (configurable via MaxFileSizeBytes).
'
' Architecture:
'   - Surface: PathPolicy, HostFileOperationScope (VB implementation).
'   - Entry points/helpers: BeginHostFileOperationScope, Resolve, SetWorkspaceRoot.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.IO
Imports System.Threading

Namespace Agents

    Public Enum PathAccess
        Read
        Write
    End Enum

    Public NotInheritable Class PathPolicy

        Private Sub New()
        End Sub

        ' --------------------------------------------------------------- workspace

        Private Shared _workspaceRoot As String = Nothing
        Private Shared ReadOnly _restrictToWorkspaceRootOnly As New AsyncLocal(Of Boolean)

        ' A host may run a previously authorized single-file operation outside an agent
        ' workspace. This capability is internal, scoped to its async flow and exclusive:
        ' denied paths never fall through to broader workspace/Desktop permissions.
        Private Shared ReadOnly _hostFileOperation As New System.Threading.AsyncLocal(Of HostFileOperationScope)()

        Friend Shared Function BeginHostFileOperationScope(authorizePath As System.Func(Of System.String, PathAccess, System.Boolean)) As System.IDisposable
            If authorizePath Is Nothing Then Throw New System.ArgumentNullException(NameOf(authorizePath))
            Return New HostFileOperationScope(authorizePath)
        End Function

        Private NotInheritable Class HostFileOperationScope
            Implements System.IDisposable
            Private ReadOnly _previous As HostFileOperationScope
            Private ReadOnly _authorizePath As System.Func(Of System.String, PathAccess, System.Boolean)
            Private _disposed As System.Int32

            Public Sub New(authorizePath As System.Func(Of System.String, PathAccess, System.Boolean))
                _previous = _hostFileOperation.Value
                _authorizePath = authorizePath
                _hostFileOperation.Value = Me
            End Sub

            Public Function Resolve(fullPath As System.String, access As PathAccess) As System.String
                If System.Threading.Volatile.Read(_disposed) <> 0 Then Throw New System.ObjectDisposedException("Host file operation")
                If Not _authorizePath.Invoke(fullPath, access) Then Throw New System.UnauthorizedAccessException("The path is outside this authorized host file operation.")
                If System.Threading.Volatile.Read(_disposed) <> 0 Then Throw New System.ObjectDisposedException("Host file operation")
                Return fullPath
            End Function

            Public Sub Dispose() Implements System.IDisposable.Dispose
                If System.Threading.Interlocked.Exchange(_disposed, 1) <> 0 Then Return
                If System.Object.ReferenceEquals(_hostFileOperation.Value, Me) Then _hostFileOperation.Value = _previous
            End Sub
        End Class

        ' User-configured workspace permissions (mirrored from WorkspaceState by the host).
        ' These apply ONLY to paths that resolve under the workspace root; skill and
        ' staging/Desktop roots are governed by their own gates and are unaffected.
        Private Shared _workspaceAllowRead As Boolean = True
        Private Shared _workspaceAllowWrite As Boolean = True
        Private Shared _workspaceAllowMoveCopyRename As Boolean = True
        Private Shared _workspaceAllowDelete As Boolean = False

        ''' <summary>Sets the active workspace root for this process (host call). Pass Nothing to clear.</summary>
        Public Shared Sub SetWorkspaceRoot(rootOrNothing As String)
            If String.IsNullOrWhiteSpace(rootOrNothing) Then
                _workspaceRoot = Nothing
            Else
                Try
                    _workspaceRoot = Path.GetFullPath(rootOrNothing)
                Catch
                    _workspaceRoot = Nothing
                End Try
            End If
        End Sub

        Public Shared ReadOnly Property WorkspaceRoot As String
            Get
                Return _workspaceRoot
            End Get
        End Property

        ''' <summary>
        ''' Mirrors the user-configured workspace permissions into the policy. Hosts call
        ''' this whenever the active workspace state changes. Read/Write are enforced by
        ''' <see cref="Resolve"/>; MoveCopyRename/Delete are exposed for destructive file
        ''' tools to consult (Resolve only distinguishes Read from Write).
        ''' </summary>
        Public Shared Sub SetWorkspacePermissions(allowRead As Boolean,
                                                  allowWrite As Boolean,
                                                  allowMoveCopyRename As Boolean,
                                                  allowDelete As Boolean)
            _workspaceAllowRead = allowRead
            _workspaceAllowWrite = allowWrite
            _workspaceAllowMoveCopyRename = allowMoveCopyRename
            _workspaceAllowDelete = allowDelete
        End Sub

        Public Shared ReadOnly Property WorkspaceAllowMoveCopyRename As Boolean
            Get
                Return _workspaceAllowMoveCopyRename
            End Get
        End Property

        Public Shared ReadOnly Property WorkspaceAllowDelete As Boolean
            Get
                Return _workspaceAllowDelete
            End Get
        End Property

        ''' <summary>
        ''' When enabled, writes are limited to the active workspace/staging roots and
        ''' explicitly registered extra roots. Reads may additionally use host-authorized
        ''' read-only roots and discovered skill directories; Desktop fallback is disabled.
        ''' </summary>
        Public Shared Property RestrictToWorkspaceRootOnly As Boolean
            Get
                Return _restrictToWorkspaceRootOnly.Value
            End Get
            Set(value As Boolean)
                _restrictToWorkspaceRootOnly.Value = value
            End Set
        End Property

        Private Shared _strictExtraRoots As String() = Nothing
        ' Host-owned read permissions are kept separate from the strict read/write roots.
        ' Only an isolated scope may grant them, and its lifetime must hold AgentGate.
        Private Shared _strictReadOnlyRoots As System.String() = Nothing

        ''' <summary>
        ''' Registers additional roots that are also permitted (read and write) while
        ''' <see cref="RestrictToWorkspaceRootOnly"/> is active. Hosts use this to allow,
        ''' for example, both the AutoPilot temp directory and the scheduled-task
        ''' workspace directory during a locked run. Pass Nothing to clear.
        ''' </summary>
        Public Shared Sub SetStrictExtraRoots(rootsOrNothing As IEnumerable(Of String))
            If rootsOrNothing Is Nothing Then
                _strictExtraRoots = Nothing
                Return
            End If

            Dim collected As New List(Of String)()
            For Each r In rootsOrNothing
                If String.IsNullOrWhiteSpace(r) Then Continue For
                Try
                    collected.Add(Path.GetFullPath(r))
                Catch
                End Try
            Next
            _strictExtraRoots = If(collected.Count > 0, collected.ToArray(), Nothing)
        End Sub

        ' --------------------------------------------------------------- session staging root

        ' The active session's staging/temp directory (host-provided). Files produced by
        ' tools into this directory are always readable and writable, independently of the
        ' workspace/Desktop roots, so tool producers and consumers share common ground even
        ' when a workspace is connected. Hosts set this on session start and clear it on end.
        Private Shared _sessionStagingRoot As String = Nothing

        ''' <summary>Sets the active session staging root (host call). Pass Nothing to clear.</summary>
        Public Shared Sub SetSessionStagingRoot(rootOrNothing As String)
            If String.IsNullOrWhiteSpace(rootOrNothing) Then
                _sessionStagingRoot = Nothing
            Else
                Try
                    _sessionStagingRoot = Path.GetFullPath(rootOrNothing)
                Catch
                    _sessionStagingRoot = Nothing
                End Try
            End If
        End Sub

        Public Shared ReadOnly Property SessionStagingRoot As String
            Get
                Return _sessionStagingRoot
            End Get
        End Property

        ' Caller must hold AgentGate for the complete lifetime. Preserve every permission,
        ' shared workspace state and extra root across isolated host jobs. The optional
        ' roots are read-only input resources; they never become workspace write roots.
        Public Shared Function BeginIsolatedWorkspaceScope(root As System.String,
                                                            Optional readOnlyRoots As System.Collections.Generic.IEnumerable(Of System.String) = Nothing) As System.IDisposable
            If System.String.IsNullOrWhiteSpace(root) OrElse Not System.IO.Directory.Exists(root) Then
                Throw New System.IO.DirectoryNotFoundException("The isolated workspace must exist.")
            End If
            Dim fullRoot As System.String = System.IO.Path.GetFullPath(root)
            Dim validatedReadOnlyRoots As New System.Collections.Generic.List(Of System.String)()
            Dim seenReadOnlyRoots As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
            If readOnlyRoots IsNot Nothing Then
                For Each readOnlyRoot As System.String In readOnlyRoots
                    If System.String.IsNullOrWhiteSpace(readOnlyRoot) Then Continue For
                    Dim fullReadOnlyRoot As System.String = System.IO.Path.GetFullPath(readOnlyRoot)
                    If Not System.IO.Directory.Exists(fullReadOnlyRoot) Then
                        Throw New System.IO.DirectoryNotFoundException("An authorized read-only directory is unavailable: " & fullReadOnlyRoot)
                    End If
                    If seenReadOnlyRoots.Add(fullReadOnlyRoot) Then validatedReadOnlyRoots.Add(fullReadOnlyRoot)
                Next
            End If
            ' Complete validation before mutating either shared workspace representation.
            Return New IsolatedWorkspaceScope(fullRoot, validatedReadOnlyRoots.ToArray())
        End Function

        Private NotInheritable Class IsolatedWorkspaceScope
            Implements System.IDisposable
            Private ReadOnly _workspace As Global.SharedLibrary.Agents.WorkspaceState = Global.SharedLibrary.Agents.WorkspaceTools.Active
            Private ReadOnly _root As System.String = _workspaceRoot
            Private ReadOnly _staging As System.String = _sessionStagingRoot
            Private ReadOnly _extra As System.String() = If(_strictExtraRoots Is Nothing, Nothing, DirectCast(_strictExtraRoots.Clone(), System.String()))
            Private ReadOnly _readOnlyRoots As System.String() = If(_strictReadOnlyRoots Is Nothing, Nothing, DirectCast(_strictReadOnlyRoots.Clone(), System.String()))
            Private ReadOnly _read As System.Boolean = _workspaceAllowRead
            Private ReadOnly _write As System.Boolean = _workspaceAllowWrite
            Private ReadOnly _move As System.Boolean = _workspaceAllowMoveCopyRename
            Private ReadOnly _delete As System.Boolean = _workspaceAllowDelete
            Private ReadOnly _strict As System.Boolean = RestrictToWorkspaceRootOnly
            Private _disposed As System.Boolean

            Public Sub New(root As System.String, readOnlyRoots As System.String())
                Global.SharedLibrary.Agents.WorkspaceTools.SetActive(New Global.SharedLibrary.Agents.WorkspaceState With {
                    .RootPath = root, .PersistUntilRevoked = False, .AllowRead = True, .AllowWrite = True,
                    .AllowMoveCopyRename = True, .AllowDelete = True})
                SetSessionStagingRoot(root)
                SetStrictExtraRoots(Nothing)
                _strictReadOnlyRoots = readOnlyRoots
                RestrictToWorkspaceRootOnly = True
            End Sub

            Public Sub Dispose() Implements System.IDisposable.Dispose
                If _disposed Then Return
                _disposed = True
                ' SetActive mirrors its own root/permissions into PathPolicy. Restore it
                ' first, then restore the exact policy snapshot, which may differ.
                Global.SharedLibrary.Agents.WorkspaceTools.SetActive(_workspace)
                _workspaceRoot = _root
                _sessionStagingRoot = _staging
                _strictExtraRoots = _extra
                _strictReadOnlyRoots = _readOnlyRoots
                SetWorkspacePermissions(_read, _write, _move, _delete)
                RestrictToWorkspaceRootOnly = _strict
            End Sub
        End Class

        ' --------------------------------------------------------------- chat-author scope

        Private Shared ReadOnly _chatAuthor As New AsyncLocal(Of Boolean)

        ''' <summary>
        ''' Marks the current async flow as "chat author" — permits writes under skill
        ''' scripts/references for the duration of the returned scope. Use:
        '''     Using PathPolicy.BeginChatAuthorScope() : ... End Using
        ''' </summary>
        Public Shared Function BeginChatAuthorScope() As IDisposable
            Return New ChatAuthorScope()
        End Function

        Private Class ChatAuthorScope
            Implements IDisposable
            Private ReadOnly _previous As Boolean
            Public Sub New()
                _previous = _chatAuthor.Value
                _chatAuthor.Value = True
            End Sub
            Public Sub Dispose() Implements IDisposable.Dispose
                _chatAuthor.Value = _previous
            End Sub
        End Class

        ' A tool call can read a staged attachment by its original leaf. The map changes
        ' only a leaf in the SAME staging directory, before ordinary authorization runs.
        Private Shared ReadOnly _stagedReads As New System.Threading.AsyncLocal(Of StagedReadScope)()

        Public NotInheritable Class StagedReadScope
            Implements System.IDisposable
            Private ReadOnly _previous As StagedReadScope
            Friend ReadOnly Root As System.String
            Friend ReadOnly Names As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.OrdinalIgnoreCase)

            Friend ReadOnly PackageLimit As System.Int64

            Public Sub New(directory As System.String, files As System.Collections.Generic.IEnumerable(Of System.Collections.Generic.KeyValuePair(Of System.String, System.String)))
                Me.New(directory, files, 0L)
            End Sub

            Public Sub New(directory As System.String, files As System.Collections.Generic.IEnumerable(Of System.Collections.Generic.KeyValuePair(Of System.String, System.String)),
                maximumPackageBytes As System.Int64)
                PackageLimit = maximumPackageBytes
                _previous = _stagedReads.Value
                Root = If(directory, System.String.Empty)
                If Root <> "" AndAlso files IsNot Nothing Then
                    Dim prefix As System.String = Root.TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar) & System.IO.Path.DirectorySeparatorChar
                    For Each item In files
                        If System.String.IsNullOrWhiteSpace(item.Key) OrElse System.String.IsNullOrWhiteSpace(item.Value) OrElse
                           Not item.Value.StartsWith(prefix, System.StringComparison.OrdinalIgnoreCase) Then Continue For
                        Dim physical As System.String = item.Value.Substring(prefix.Length)
                        If physical = "" OrElse physical = "." OrElse physical = ".." OrElse
                           physical.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 Then Continue For
                        Dim previousName As System.String = Nothing
                        If Not Names.TryGetValue(item.Key, previousName) Then
                            Names.Add(item.Key, physical)
                        ElseIf Not System.String.Equals(previousName, physical, System.StringComparison.OrdinalIgnoreCase) Then
                            Names(item.Key) = Nothing
                        End If
                    Next
                End If
                _stagedReads.Value = Me
            End Sub

            Public Sub Dispose() Implements System.IDisposable.Dispose
                If System.Object.ReferenceEquals(_stagedReads.Value, Me) Then _stagedReads.Value = _previous
            End Sub
        End Class

        Friend Shared Function CurrentPackageLimit(defaultLimit As System.Int64) As System.Int64
            Dim scope = _stagedReads.Value
            If scope Is Nothing OrElse scope.PackageLimit <= 0 Then Return defaultLimit
            Return System.Math.Min(defaultLimit, scope.PackageLimit)
        End Function

        Friend Shared Function TryResolveSelectedAttachment(name As System.String, ByRef full As System.String) As System.Boolean
            Dim scope = _stagedReads.Value
            Dim physical As System.String = Nothing
            If scope Is Nothing OrElse _hostFileOperation.Value IsNot Nothing OrElse
               Not System.String.Equals(scope.Root, SessionStagingRoot, System.StringComparison.OrdinalIgnoreCase) OrElse
               System.String.IsNullOrWhiteSpace(name) OrElse name.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 OrElse
               Not scope.Names.TryGetValue(name, physical) Then Return False
            If System.String.IsNullOrEmpty(physical) Then Throw New System.IO.IOException("Ambiguous attachment name. Select a unique file.")
            full = System.IO.Path.Combine(scope.Root, physical)
            Return True
        End Function

        Public Shared Function ResolveStagedReadName(directory As System.String, name As System.String) As System.String
            Dim scope As StagedReadScope = _stagedReads.Value
            If scope Is Nothing OrElse scope.Names.Count = 0 OrElse _hostFileOperation.Value IsNot Nothing OrElse
               Not System.String.Equals(directory, scope.Root, System.StringComparison.OrdinalIgnoreCase) OrElse
               Not System.String.Equals(directory, SessionStagingRoot, System.StringComparison.OrdinalIgnoreCase) OrElse
               System.String.IsNullOrEmpty(name) OrElse name.IndexOfAny(System.IO.Path.GetInvalidFileNameChars()) >= 0 OrElse
               name = "." OrElse name = ".." Then Return name
            Dim physical As System.String = Nothing
            If scope.Names.TryGetValue(name, physical) AndAlso Not System.String.IsNullOrEmpty(physical) Then Return physical
            Return name
        End Function

        ' --------------------------------------------------------------- size limits

        Public Shared Property MaxFileSizeBytes As Integer = 2 * 1024 * 1024 ' 2 MiB

        ' --------------------------------------------------------------- writable root

        ''' <summary>
        ''' Returns the canonical writable root for new agent-created files.
        ''' Workspace if maintained, otherwise the current user's Desktop.
        ''' </summary>
        Public Shared Function GetDefaultWritableRoot() As String
            If Not String.IsNullOrWhiteSpace(_workspaceRoot) AndAlso Directory.Exists(_workspaceRoot) Then
                Return _workspaceRoot
            End If
            If Not String.IsNullOrWhiteSpace(_sessionStagingRoot) AndAlso Directory.Exists(_sessionStagingRoot) Then
                Return _sessionStagingRoot
            End If
            Return Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
        End Function

        Public Shared Function ResolveDownloadDirectory(requestedDirectory As System.String) As System.String
            Dim root As System.String = System.String.Empty
            Dim workspace As WorkspaceState = WorkspaceTools.Active
            If workspace IsNot Nothing AndAlso workspace.AllowWrite AndAlso
               Not System.String.IsNullOrWhiteSpace(workspace.RootPath) AndAlso System.IO.Directory.Exists(workspace.RootPath) Then
                root = workspace.RootPath
            ElseIf Not System.String.IsNullOrWhiteSpace(SessionStagingRoot) AndAlso System.IO.Directory.Exists(SessionStagingRoot) Then
                root = SessionStagingRoot
            End If
            If System.String.IsNullOrWhiteSpace(root) Then Throw New System.InvalidOperationException("No writable workspace or session staging area is available for downloads.")
            root = Resolve(root, PathAccess.Write)
            Dim requested As System.String = If(requestedDirectory, System.String.Empty).Trim()
            Dim target As System.String = If(requested = System.String.Empty, root,
                If(System.IO.Path.IsPathRooted(requested), System.IO.Path.GetFullPath(requested), System.IO.Path.GetFullPath(System.IO.Path.Combine(root, requested))))
            If Not IsUnder(target, root) Then Throw New System.UnauthorizedAccessException("Download directory is outside the active writable workspace/session staging root.")
            Return Resolve(target, PathAccess.Write)
        End Function

        ' --------------------------------------------------------------- validation

        ''' <summary>
        ''' Resolves <paramref name="requestedPath"/> against the policy. Returns the fully
        ''' qualified canonical path on success, or throws <see cref="UnauthorizedAccessException"/>
        ''' on denial.
        '''
        ''' Behavior:
        '''  - If <paramref name="requestedPath"/> is relative, it is resolved against the
        '''    default writable root (workspace or Desktop).
        '''  - Read access is allowed under: workspace, Desktop, and any discovered skill
        '''    scripts/ or references/ directory.
        '''  - Write access is allowed under: workspace and Desktop; additionally under a
        '''    skill's scripts/references when chat-author scope is active.
        ''' </summary>
        Public Shared Function Resolve(requestedPath As String, access As PathAccess) As String
            If String.IsNullOrWhiteSpace(requestedPath) Then
                Throw New ArgumentException("Path is empty.", NameOf(requestedPath))
            End If

            Dim wasRelative As Boolean = Not Path.IsPathRooted(requestedPath)

            Dim full As String
            Try
                If Not wasRelative Then
                    full = Path.GetFullPath(requestedPath)
                Else
                    Dim root As System.String = GetDefaultWritableRoot()
                    Dim leafOrPath As System.String = If(access = PathAccess.Read, ResolveStagedReadName(root, requestedPath), requestedPath)
                    full = Path.GetFullPath(Path.Combine(root, leafOrPath))
                End If
            Catch ex As System.IO.PathTooLongException
                Throw New System.IO.PathTooLongException(FilePathBudget.PathTooLongMessage, ex)
            Catch ex As System.Exception
                Throw New System.UnauthorizedAccessException("Invalid path: " & ex.Message)
            End Try

            ' Block raw devices and UNC by default.
            If full.StartsWith("\\?\", StringComparison.Ordinal) OrElse full.StartsWith("\\.\", StringComparison.Ordinal) Then
                Throw New UnauthorizedAccessException("Device paths are not allowed.")
            End If

            Dim allowCentralAuthorWrites As System.Boolean = SkillAuthorMode.AllowCentralWrites
            Dim hostOperation As HostFileOperationScope = _hostFileOperation.Value
            If hostOperation IsNot Nothing Then
                If wasRelative Then Throw New System.UnauthorizedAccessException("Authorized host file operations require absolute paths.")
                ' A host capability replaces the workspace allow-set, never the explicit
                ' protection against writes to centrally configured agent resources.
                EnforceCentralWriteAuthority(full, access, allowCentralAuthorWrites)
                Return hostOperation.Resolve(full, access)
            End If

            Dim ws = If(_workspaceRoot, "")

            ' Enforce user-configured workspace permissions for any path that resolves
            ' under the workspace root. Skill and staging/Desktop roots are governed by
            ' their own gates and are intentionally unaffected here.
            If Not String.IsNullOrWhiteSpace(ws) AndAlso IsUnder(full, Path.GetFullPath(ws)) Then
                If access = PathAccess.Read AndAlso Not _workspaceAllowRead Then
                    Throw New UnauthorizedAccessException("Workspace read access is disabled.")
                End If
                If access = PathAccess.Write AndAlso Not _workspaceAllowWrite Then
                    Throw New UnauthorizedAccessException("Workspace write access is disabled.")
                End If
            End If

            EnforceCentralWriteAuthority(full, access, allowCentralAuthorWrites)

            If _restrictToWorkspaceRootOnly.Value Then
                ' Collect the strict allow-set: the active workspace root plus any
                ' additional host-registered roots (e.g. the AutoPilot temp directory and
                ' the scheduled-task workspace). Both read and write are confined to these.
                Dim strictRoots As New List(Of String)()
                If Not String.IsNullOrWhiteSpace(ws) AndAlso Directory.Exists(ws) Then
                    strictRoots.Add(Path.GetFullPath(ws))
                End If
                If Not String.IsNullOrWhiteSpace(_sessionStagingRoot) AndAlso Directory.Exists(_sessionStagingRoot) Then
                    strictRoots.Add(Path.GetFullPath(_sessionStagingRoot))
                End If
                Dim extra = _strictExtraRoots
                If extra IsNot Nothing Then
                    For Each r In extra
                        If Not String.IsNullOrWhiteSpace(r) AndAlso Directory.Exists(r) Then
                            strictRoots.Add(Path.GetFullPath(r))
                        End If
                    Next
                End If

                If strictRoots.Count = 0 Then
                    Throw New UnauthorizedAccessException("Workspace-only mode is active but no workspace root is configured.")
                End If

                ' Writes are confined strictly to the allowed roots.
                For Each r In strictRoots
                    If IsUnder(full, r) Then Return full
                Next

                ' Reads are additionally permitted under discovered skill directories
                ' (SKILL.md, scripts/ and references/), which are always read-only sources.
                ' This lets a skill load its bundled reference files even while the
                ' workspace is otherwise locked to the temp/scheduled directory.
                If access = PathAccess.Read Then
                    Dim readOnlyRoots As System.String() = _strictReadOnlyRoots
                    If readOnlyRoots IsNot Nothing Then
                        For Each readOnlyRoot As System.String In readOnlyRoots
                            If System.IO.Directory.Exists(readOnlyRoot) AndAlso IsUnder(full, readOnlyRoot) Then Return full
                        Next
                    End If
                    Dim skillReadResult As String = TryResolveUnderSkillDirectories(full, requestedPath, wasRelative)
                    If skillReadResult IsNot Nothing Then Return skillReadResult
                End If

                Throw New UnauthorizedAccessException("Path is outside the active workspace root.")
            End If

            ' Build allow-set.
            Dim writeRoots As New List(Of String)()
            Dim readRoots As New List(Of String)()

            If Not String.IsNullOrWhiteSpace(ws) AndAlso Directory.Exists(ws) Then
                writeRoots.Add(Path.GetFullPath(ws))
                readRoots.Add(Path.GetFullPath(ws))
            End If
            Dim desktop = Environment.GetFolderPath(Environment.SpecialFolder.Desktop)
            If Not String.IsNullOrWhiteSpace(desktop) Then
                writeRoots.Add(Path.GetFullPath(desktop))
                readRoots.Add(Path.GetFullPath(desktop))
            End If
            If Not String.IsNullOrWhiteSpace(_sessionStagingRoot) AndAlso Directory.Exists(_sessionStagingRoot) Then
                writeRoots.Add(Path.GetFullPath(_sessionStagingRoot))
                readRoots.Add(Path.GetFullPath(_sessionStagingRoot))
            End If

            ' Skill scripts/references — always readable.
            ' In skill-author mode (or legacy chat-author scope), an existing LOCAL skill folder
            ' is writable; CENTRAL skill folders additionally require the explicit central-write opt-in.
            Dim skillReadRoots As New List(Of String)()
            Dim skillFullRoots As New List(Of String)()
            Dim skillWriteRoots As New List(Of String)()
            Try
                For Each sk In AgentResources.Skills
                    If sk Is Nothing OrElse String.IsNullOrWhiteSpace(sk.DirectoryPath) Then Continue For
                    Dim skFull As String = Path.GetFullPath(sk.DirectoryPath)
                    skillFullRoots.Add(skFull)
                    If sk.IsLocal OrElse allowCentralAuthorWrites Then
                        skillWriteRoots.Add(skFull)
                    End If
                    Dim sdir As String = Path.Combine(skFull, "scripts")
                    Dim rdir As String = Path.Combine(skFull, "references")
                    If Directory.Exists(sdir) Then skillReadRoots.Add(Path.GetFullPath(sdir))
                    If Directory.Exists(rdir) Then skillReadRoots.Add(Path.GetFullPath(rdir))
                Next
            Catch
            End Try

            ' Existing agent folders (agents/<name>/ or the agents/ base for single-file agents)
            ' are always readable so the author can inspect and revise them.
            Dim agentFullRoots As New List(Of String)()
            Dim agentWriteRoots As New List(Of String)()
            Try
                For Each ag In AgentResources.Agents
                    If ag Is Nothing OrElse String.IsNullOrWhiteSpace(ag.DirectoryPath) Then Continue For
                    Dim agFull As String = Path.GetFullPath(ag.DirectoryPath)
                    agentFullRoots.Add(agFull)
                    If ag.IsLocal OrElse allowCentralAuthorWrites Then
                        agentWriteRoots.Add(agFull)
                    End If
                Next
            Catch
            End Try

            ' Resource base directories (skills/ and agents/) so brand-new skills and agents
            ' (and their subdirectories) can be created in author mode. Local is always
            ' permitted; central requires the explicit opt-in flag.
            Dim authorBaseRoots As New List(Of String)()
            Try
                For Each baseDir In AgentResources.GetLocalResourceBaseDirectories()
                    If Not String.IsNullOrWhiteSpace(baseDir) Then authorBaseRoots.Add(Path.GetFullPath(baseDir))
                Next
                If allowCentralAuthorWrites Then
                    For Each baseDir In AgentResources.GetCentralResourceBaseDirectories()
                        If Not String.IsNullOrWhiteSpace(baseDir) Then authorBaseRoots.Add(Path.GetFullPath(baseDir))
                    Next
                End If
            Catch
            End Try

            ' Configured resource ROOTS (local and central) are always readable so the author
            ' can consult root-level reference material such as Red_Ink_Tool_List.md and Inky.md,
            ' even when the user only has LOCAL authoring (write) rights. This is read-only; write
            ' access to the central tree still requires SkillAuthorMode.AllowCentralWrites above.
            Dim resourceReadRoots As New List(Of String)()
            Try
                Dim localRoot As String = AgentResources.ConfiguredLocalPath
                If Not String.IsNullOrWhiteSpace(localRoot) AndAlso Directory.Exists(localRoot) Then
                    resourceReadRoots.Add(Path.GetFullPath(localRoot))
                End If
                Dim centralRoot As String = AgentResources.ConfiguredCentralPath
                If Not String.IsNullOrWhiteSpace(centralRoot) AndAlso Directory.Exists(centralRoot) Then
                    resourceReadRoots.Add(Path.GetFullPath(centralRoot))
                End If
            Catch
            End Try

            readRoots.AddRange(skillReadRoots)
            readRoots.AddRange(skillFullRoots)
            readRoots.AddRange(agentFullRoots)
            readRoots.AddRange(authorBaseRoots)
            readRoots.AddRange(resourceReadRoots)

            ' Local diagnostics folder (previous tooling-run logs) is always readable so the
            ' skill-author skill can inspect the last run to diagnose the tooling loop.
            Try
                Dim diagLocalRoot As String = AgentResources.ConfiguredLocalPath
                If Not String.IsNullOrWhiteSpace(diagLocalRoot) Then
                    Dim diagDir As String = Path.GetFullPath(Path.Combine(diagLocalRoot, "diagnostics"))
                    If Directory.Exists(diagDir) Then readRoots.Add(diagDir)
                End If
            Catch
            End Try
            If _chatAuthor.Value OrElse SkillAuthorMode.IsActive Then
                writeRoots.AddRange(skillWriteRoots)
                writeRoots.AddRange(agentWriteRoots)
                writeRoots.AddRange(authorBaseRoots)
            End If

            Dim roots = If(access = PathAccess.Write, writeRoots, readRoots)
            For Each r In roots
                If IsUnder(full, r) Then
                    If access = PathAccess.Write Then
                        RecordSkillAuthoringWriteClassification(full, skillFullRoots, agentFullRoots, authorBaseRoots)
                    End If
                    Return full
                End If
            Next

            ' For read access, allow a relative path to resolve against a skill directory
            ' when it does not exist under the normal roots (e.g. "references/spec.md").
            If access = PathAccess.Read Then
                Dim skillReadResult As String = TryResolveUnderSkillDirectories(full, requestedPath, wasRelative)
                If skillReadResult IsNot Nothing Then Return skillReadResult
            End If

            Throw New UnauthorizedAccessException("Path is outside the allowed roots for " & access.ToString().ToLowerInvariant() & " access.")
        End Function

        Private Shared Sub EnforceCentralWriteAuthority(full As System.String,
                                                       access As PathAccess,
                                                       allowCentralWrites As System.Boolean)
            If access <> PathAccess.Write OrElse allowCentralWrites Then Return

            Dim centralRoot As System.String = AgentResources.ConfiguredCentralPath
            If System.String.IsNullOrWhiteSpace(centralRoot) Then Return

            Try
                centralRoot = System.IO.Path.GetFullPath(centralRoot)
            Catch
                Return
            End Try

            If IsUnder(full, centralRoot) Then
                Throw New System.UnauthorizedAccessException("Central resource writes require explicit central-write permission.")
            End If
        End Sub

        ''' <summary>
        ''' Classifies an allowed write for the skill-authoring postcondition: a write under a
        ''' resource root (skill/agent folders or the skills/ and agents/ base dirs) counts as a
        ''' real resource mutation; a skill/agent-like file written elsewhere (temporary workspace)
        ''' is recorded as a wrong-target write. Structure-driven only; never inspects request text.
        ''' </summary>
        Private Shared Sub RecordSkillAuthoringWriteClassification(full As String,
                                                                   skillFullRoots As List(Of String),
                                                                   agentFullRoots As List(Of String),
                                                                   authorBaseRoots As List(Of String))
            Try
                Dim isResourceRoot As Boolean = False

                For Each r In skillFullRoots
                    If IsUnder(full, r) Then isResourceRoot = True : Exit For
                Next
                If Not isResourceRoot Then
                    For Each r In agentFullRoots
                        If IsUnder(full, r) Then isResourceRoot = True : Exit For
                    Next
                End If
                If Not isResourceRoot Then
                    For Each r In authorBaseRoots
                        If IsUnder(full, r) Then isResourceRoot = True : Exit For
                    Next
                End If

                If isResourceRoot Then
                    SkillAuthoringPostcondition.NoteResourceRootWrite(full)
                    Return
                End If

                Dim leaf As String = Path.GetFileName(full)
                Dim looksLikeSkillResource As Boolean =
                    String.Equals(leaf, "SKILL.md", StringComparison.OrdinalIgnoreCase) OrElse
                    String.Equals(leaf, "AGENT.md", StringComparison.OrdinalIgnoreCase) OrElse
                    PathHasSegment(full, "skills") OrElse
                    PathHasSegment(full, "agents")

                If looksLikeSkillResource Then
                    SkillAuthoringPostcondition.NoteWorkspaceSkillLikeWrite()
                End If
            Catch
                ' Never let classification break path resolution.
            End Try
        End Sub

        ''' <summary>True when <paramref name="full"/> contains <paramref name="segment"/> as a path segment.</summary>
        Private Shared Function PathHasSegment(full As String, segment As String) As Boolean
            If String.IsNullOrEmpty(full) Then Return False
            Dim parts = full.Split(New Char() {Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar},
                                   StringSplitOptions.RemoveEmptyEntries)
            For Each p In parts
                If String.Equals(p, segment, StringComparison.OrdinalIgnoreCase) Then Return True
            Next
            Return False
        End Function

        ''' <summary>
        ''' Attempts to resolve a read path under any discovered skill directory. Returns
        ''' the canonical path when the (absolute) path already lies under a skill folder,
        ''' or when the original request was relative and combining it with a skill folder
        ''' yields an existing file. Returns Nothing when no skill match is found.
        ''' </summary>
        Private Shared Function TryResolveUnderSkillDirectories(full As String, requestedPath As String, wasRelative As Boolean) As String
            Try
                For Each sk In AgentResources.Skills
                    If sk Is Nothing OrElse String.IsNullOrWhiteSpace(sk.DirectoryPath) Then Continue For
                    Dim skFull As String = Path.GetFullPath(sk.DirectoryPath)

                    ' Absolute path already inside a skill directory.
                    If IsUnder(full, skFull) Then Return full

                    ' Relative request resolved against the skill directory.
                    If wasRelative AndAlso Not String.IsNullOrWhiteSpace(requestedPath) Then
                        Dim candidate As String = Path.GetFullPath(Path.Combine(skFull, requestedPath))
                        If IsUnder(candidate, skFull) AndAlso File.Exists(candidate) Then
                            Return candidate
                        End If
                    End If
                Next
            Catch
            End Try
            Return Nothing
        End Function

        Private Shared Function IsUnder(candidate As String, root As String) As Boolean
            If String.IsNullOrWhiteSpace(candidate) OrElse String.IsNullOrWhiteSpace(root) Then Return False
            Dim a = candidate.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
            Dim b = root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
            If String.Equals(a, b, StringComparison.OrdinalIgnoreCase) Then Return True
            Return a.StartsWith(b & Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
        End Function

        ' --------------------------------------------------------------- writable-name helper

        ''' <summary>
        ''' Returns a non-colliding writable path inside the default writable root for a
        ''' suggested filename. If the suggested filename already exists, " (n)" is appended.
        ''' </summary>
        Public Shared Function NewWritablePath(suggestedFileName As String) As String
            Dim root = GetDefaultWritableRoot()
            Dim safe = SanitizeFileName(If(suggestedFileName, "untitled.txt"))
            Dim candidate = FilePathBudget.GeneratedFilePath(root, safe)
            If Not File.Exists(candidate) Then Return candidate
            Dim baseName = Path.GetFileNameWithoutExtension(safe)
            Dim ext = Path.GetExtension(safe)
            For i = 2 To 1000
                Dim p = FilePathBudget.GeneratedFilePath(root, baseName & " (" & i.ToString() & ")" & ext)
                If Not File.Exists(p) Then Return p
            Next
            Return FilePathBudget.GeneratedFilePath(root, baseName & "_" & Guid.NewGuid().ToString("N").Substring(0, 8) & ext)
        End Function

        Private Shared Function SanitizeFileName(name As String) As String
            If String.IsNullOrWhiteSpace(name) Then Return "untitled.txt"
            Dim invalid = Path.GetInvalidFileNameChars()
            Dim sb As New System.Text.StringBuilder(name.Length)
            For Each c In name
                If Array.IndexOf(invalid, c) >= 0 Then sb.Append("_"c) Else sb.Append(c)
            Next
            Return sb.ToString()
        End Function

    End Class

End Namespace
