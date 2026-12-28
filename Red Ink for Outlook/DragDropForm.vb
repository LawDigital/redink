' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: DragDropForm.vb
' Purpose:
'   Outlook file/folder selection dialog used by workflows that need a local
'   file, directory, or either kind of path from the user.
'
' Architecture:
'   Implements the behavioral half of the WinForms dialog (selection mode,
'   foreground ownership, drag/drop validation, and selected-path state); the
'   generated control layout remains in DragDropForm.Designer.vb.
' =============================================================================

Option Explicit On
Option Strict On

Imports System.Drawing
Imports System.IO
Imports System.Windows.Forms
Imports SharedLibrary.SharedLibrary

Public Enum DragDropMode
    FileOnly = 0
    DirectoryOnly = 1
    FileOrDirectory = 2
End Enum

Partial Public Class DragDropForm
    Inherits System.Windows.Forms.Form

    Protected Overrides Sub OnShown(e As System.EventArgs)
        MyBase.OnShown(e)
        Me.TopMost = True
        SharedLibrary.SharedLibrary.SharedMethods.ForceDialogToForeground(Me)
        SharedLibrary.SharedLibrary.SharedMethods.AttachForeignForegroundWatchdog(Me)
    End Sub


    Private _selectedFilePath As String = String.Empty
    Private _selectionMode As DragDropMode = DragDropMode.FileOnly
    Private _dialogOwnerScope As System.IDisposable = Nothing

    Private Const LabelToButtonSpacing As Integer = 20
    Private Const ButtonToFormBottomSpacing As Integer = 24

    Public ReadOnly Property SelectedFilePath As String
        Get
            Return _selectedFilePath
        End Get
    End Property

    ' Opt in only for callers that work with a set of files. Keep the existing
    ' single-file, link and directory workflows unchanged for all other owners.
    Private _fileList As System.Windows.Forms.ListBox

    Friend ReadOnly Property SelectedFiles As System.String()
        Get
            If _fileList Is Nothing Then Return If(System.String.IsNullOrEmpty(_selectedFilePath), New System.String() {}, New System.String() {_selectedFilePath})
            Dim result As New System.Collections.Generic.List(Of System.String)()
            For Each entry As System.String In _fileList.Items
                result.Add(entry)
            Next
            Return result.ToArray()
        End Get
    End Property

    Friend Sub EnableFileList(existing As System.String(), openOutput As System.Action)
        If _selectionMode <> DragDropMode.FileOnly OrElse _fileList IsNot Nothing Then Throw New System.InvalidOperationException()
        Dim margin = Me.btnBrowse.Left
        Dim gap = System.Math.Max(4, margin \ 2)
        Dim panelWidth = Me.ClientSize.Width - 2 * margin
        _fileList = New System.Windows.Forms.ListBox With {
            .Left = margin, .Top = Me.btnBrowse.Bottom + gap, .Width = panelWidth, .Font = Me.btnBrowse.Font,
            .HorizontalScrollbar = True, .SelectionMode = System.Windows.Forms.SelectionMode.MultiExtended}
        _fileList.Height = _fileList.ItemHeight * 4 + 4
        Me.Controls.Add(_fileList)
        For Each entry As System.String In existing
            _fileList.Items.Add(entry)
        Next
        If openOutput IsNot Nothing Then
            Dim results As New System.Windows.Forms.Button With {.Text = "Open output folder", .AutoSize = True,
                .Font = Me.btnBrowse.Font, .Height = Me.btnBrowse.Height,
                .Left = Me.btnBrowse.Right + gap, .Top = Me.btnBrowse.Top}
            AddHandler results.Click, Sub() openOutput()
            Me.Controls.Add(results)
        End If
        ' A drop or Browse returns the files as usual. With an existing
        ' selection the user can also confirm removals without adding files.
        If existing.Length = 0 Then
            _fileList.Visible = False
            Return
        End If
        Dim row As New System.Windows.Forms.FlowLayoutPanel With {.Left = margin, .Top = _fileList.Bottom + gap,
            .AutoSize = True, .MaximumSize = New System.Drawing.Size(panelWidth, 0), .WrapContents = True}
        Dim remove As New System.Windows.Forms.Button With {.Text = "Remove", .Enabled = False, .AutoSize = True, .Font = Me.btnBrowse.Font}
        Dim clear As New System.Windows.Forms.Button With {.Text = "Clear", .AutoSize = True, .Font = Me.btnBrowse.Font}
        Dim accept As New System.Windows.Forms.Button With {.Text = "OK", .AutoSize = True, .Font = Me.btnBrowse.Font,
            .DialogResult = System.Windows.Forms.DialogResult.OK}
        AddHandler _fileList.SelectedIndexChanged, Sub() remove.Enabled = _fileList.SelectedIndices.Count > 0
        AddHandler remove.Click, Sub()
                                     Dim indices As New System.Collections.Generic.List(Of System.Int32)()
                                     For Each index As System.Int32 In _fileList.SelectedIndices
                                         indices.Add(index)
                                     Next
                                     indices.Sort()
                                     indices.Reverse()
                                     For Each index As System.Int32 In indices
                                         _fileList.Items.RemoveAt(index)
                                     Next
                                 End Sub
        AddHandler clear.Click, Sub() _fileList.Items.Clear()
        row.Controls.AddRange(New System.Windows.Forms.Control() {remove, clear, accept})
        Me.Controls.Add(row)
        row.PerformLayout()
        Me.ClientSize = New System.Drawing.Size(Me.ClientSize.Width, row.Top + row.GetPreferredSize(New System.Drawing.Size(panelWidth, 0)).Height + margin)
    End Sub

    Private Sub AcceptFileList(paths As System.String())
        If paths Is Nothing OrElse paths.Length = 0 Then Return
        Dim known As New System.Collections.Generic.HashSet(Of System.String)(SelectedFiles, System.StringComparer.OrdinalIgnoreCase)
        Dim added As New System.Collections.Generic.List(Of System.String)()
        For Each candidate As System.String In paths
            If Not System.IO.File.Exists(candidate) Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Select existing files only. To connect a folder, use Workspace.")
                Return
            End If
            Dim fullPath = System.IO.Path.GetFullPath(candidate)
            If known.Add(fullPath) Then added.Add(fullPath)
        Next
        For Each entry As System.String In added
            _fileList.Items.Add(entry)
        Next
        _selectedFilePath = paths(0)
        Me.DialogResult = System.Windows.Forms.DialogResult.OK
        Me.Close()
    End Sub

    Public ReadOnly Property IsDirectory As Boolean
        Get
            Return Directory.Exists(_selectedFilePath)
        End Get
    End Property

    Public ReadOnly Property SelectionMode As DragDropMode
        Get
            Return _selectionMode
        End Get
    End Property

    Protected Overrides Sub OnHandleCreated(e As System.EventArgs)
        MyBase.OnHandleCreated(e)

        If _dialogOwnerScope Is Nothing Then
            _dialogOwnerScope = SharedMethods.PushDialogOwner(Me)
        End If
    End Sub

    Protected Overrides Sub OnHandleDestroyed(e As System.EventArgs)
        Dim scope As System.IDisposable = _dialogOwnerScope
        _dialogOwnerScope = Nothing

        If scope IsNot Nothing Then
            Try
                scope.Dispose()
            Catch
            End Try
        End If

        MyBase.OnHandleDestroyed(e)
    End Sub

    Public Sub New()
        Me.New(DragDropMode.FileOnly)
    End Sub

    Public Sub New(mode As DragDropMode)
        InitializeComponent()
        _selectionMode = mode

        Me.AllowDrop = True

        Select Case _selectionMode
            Case DragDropMode.FileOnly
                Me.Text = "Your File/Link"
                Me.Label2.Text = "Drop or browse for a file or link."
            Case DragDropMode.DirectoryOnly
                Me.Text = "Your Folder"
                Me.Label2.Text = "Drop or browse for a folder."
            Case DragDropMode.FileOrDirectory
                Me.Text = "Your File/Folder/Link"
                Me.Label2.Text = "Drop or browse for a file, folder, or link."
        End Select

        AdjustFormLayout()
    End Sub

    Public Sub SetInstructionText(text As String)
        Me.Label2.Text = If(text, "")
        AdjustFormLayout()
    End Sub

    Private Sub AdjustFormLayout()
        Me.Label2.PerformLayout()
        Me.btnBrowse.Top = Me.Label2.Bottom + LabelToButtonSpacing
        Me.ClientSize = New Size(Me.ClientSize.Width, Me.btnBrowse.Bottom + ButtonToFormBottomSpacing)
    End Sub

    Private Sub DragDropForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        Global.SharedLibrary.SharedLibrary.SharedMethods.ApplyStandardDialogIcon(Me)

        Me.TopMost = True
        Me.BringToFront()
        Me.Activate()

    End Sub

    Private Sub DragDropForm_DragEnter(sender As Object, e As DragEventArgs) Handles MyBase.DragEnter
        If e.Data Is Nothing Then
            e.Effect = DragDropEffects.None
            Return
        End If

        If e.Data.GetDataPresent(DataFormats.FileDrop) Then
            e.Effect = DragDropEffects.Copy
            Return
        End If

        If _fileList Is Nothing AndAlso _selectionMode <> DragDropMode.DirectoryOnly Then
            Dim droppedUrl As String = ""
            If SharedLibrary.SharedLibrary.SharedMethods.TryGetDroppedInternetLink(e.Data, droppedUrl) Then
                e.Effect = DragDropEffects.Copy
                Return
            End If
        End If

        e.Effect = DragDropEffects.None
    End Sub

    Private Async Sub DragDropForm_DragDrop(sender As Object, e As DragEventArgs) Handles MyBase.DragDrop
        Try
            If e.Data Is Nothing Then
                Return
            End If

            If e.Data.GetDataPresent(DataFormats.FileDrop) Then
                Dim paths As String() = TryCast(e.Data.GetData(DataFormats.FileDrop), String())
                If paths IsNot Nothing AndAlso paths.Length > 0 Then
                    If _fileList IsNot Nothing Then
                        AcceptFileList(paths)
                        Return
                    End If
                    Dim droppedPath As String = paths(0)
                    Dim droppedUrl As String = ""

                    If _selectionMode <> DragDropMode.DirectoryOnly AndAlso
                       String.Equals(Path.GetExtension(droppedPath), ".url", StringComparison.OrdinalIgnoreCase) Then

                        If SharedLibrary.SharedLibrary.SharedMethods.TryReadInternetShortcutUrl(droppedPath, droppedUrl) Then
                            If Await TryHandleDroppedInternetLinkAsync(droppedUrl) Then
                                Return
                            End If
                        End If

                        SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("The dropped internet shortcut could not be read. You may want to try again.")
                        Return
                    End If

                    Dim isDir As Boolean = Directory.Exists(droppedPath)
                    Dim isFile As Boolean = File.Exists(droppedPath)

                    Select Case _selectionMode
                        Case DragDropMode.FileOnly
                            If Not isFile Then
                                SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Please drop a file/link, not a folder.")
                                Return
                            End If

                        Case DragDropMode.DirectoryOnly
                            If Not isDir Then
                                SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Please drop a folder, not a file.")
                                Return
                            End If

                        Case DragDropMode.FileOrDirectory
                    End Select

                    _selectedFilePath = droppedPath
                    Me.DialogResult = DialogResult.OK
                    Me.Close()
                    Return
                End If
            End If

            If _fileList Is Nothing AndAlso _selectionMode <> DragDropMode.DirectoryOnly Then
                Dim droppedUrl As String = ""
                If SharedLibrary.SharedLibrary.SharedMethods.TryGetDroppedInternetLink(e.Data, droppedUrl) Then
                    Await TryHandleDroppedInternetLinkAsync(droppedUrl)
                    Return
                End If
            End If

        Catch ex As Exception
            SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Error: " & ex.Message)
        End Try
    End Sub

    Private Async Function TryHandleDroppedInternetLinkAsync(url As String) As System.Threading.Tasks.Task(Of Boolean)
        If _selectionMode = DragDropMode.DirectoryOnly Then
            SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Please drop a folder, not an internet link.")
            Return False
        End If

        If Globals.ThisAddIn Is Nothing Then
            SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("The dropped internet link could not be processed. You may want to try again.")
            Return False
        End If

        Dim splash As SplashScreenWorks = Nothing
        Dim tempFilePath As String = ""

        Try
            splash = ShowBusySplash("Importing website or file link, please wait...")
            Await System.Threading.Tasks.Task.Yield()

            tempFilePath = Await Globals.ThisAddIn.CreateTempFileFromUrlAsync(url)

        Finally
            CloseBusySplash(splash)
        End Try

        If String.IsNullOrWhiteSpace(tempFilePath) OrElse Not File.Exists(tempFilePath) Then
            SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("The dropped internet link could not be retrieved. You may want to try again.")
            Return False
        End If

        _selectedFilePath = tempFilePath
        Me.DialogResult = DialogResult.OK
        Me.Close()
        Return True
    End Function

    Private Function ShowBusySplash(message As String) As SplashScreenWorks
        Dim splash As New SplashScreenWorks(message)
        splash.StartPosition = FormStartPosition.CenterScreen
        splash.ShowInTaskbar = False
        splash.TopMost = True
        splash.Show(Me)
        splash.BringToFront()
        splash.Refresh()
        Return splash
    End Function

    Private Sub CloseBusySplash(splash As SplashScreenWorks)
        If splash Is Nothing Then
            Return
        End If

        Try
            If splash.IsDisposed Then
                Return
            End If

            splash.Close()
            splash.Dispose()
        Catch
        End Try
    End Sub

    Private Sub btnBrowse_Click(sender As Object, e As EventArgs) Handles btnBrowse.Click
        Select Case _selectionMode
            Case DragDropMode.FileOnly
                BrowseForFile()

            Case DragDropMode.DirectoryOnly
                BrowseForFolder()

            Case DragDropMode.FileOrDirectory
                Dim result As Integer = SharedMethods.ShowCustomYesNoBox(
                    "What do you want to browse for?",
                    "File",
                    "Folder")

                If result = 1 Then
                    BrowseForFile()
                ElseIf result = 2 Then
                    BrowseForFolder()
                End If
        End Select
    End Sub

    Private Sub BrowseForFile()
        Using ofd As New OpenFileDialog()
            If ThisAddIn.INI_AllowLegacyDocFiles Then
                ofd.Filter = "Supported Files|*.txt;*.rtf;*.doc;*.docx;*.pdf;*.xlsx;*.pptx;*.msg;*.eml;*.ini;*.csv;*.log;*.json;*.xml;*.html;*.htm;*.md;*.yaml;*.yml;*.vb;*.cs;*.js;*.ts;*.py;*.java;*.cpp;*.c;*.h;*.sql|All Files (*.*)|*.*"
            Else
                ofd.Filter = "Supported Files|*.txt;*.rtf;*.docx;*.pdf;*.xlsx;*.pptx;*.msg;*.eml;*.ini;*.csv;*.log;*.json;*.xml;*.html;*.htm;*.md;*.yaml;*.yml;*.vb;*.cs;*.js;*.ts;*.py;*.java;*.cpp;*.c;*.h;*.sql|All Files (*.*)|*.*"
            End If

            ofd.Title = "Select a File"
            ofd.Multiselect = _fileList IsNot Nothing
            If ofd.Multiselect Then
                ofd.Title = "Select files"
                ofd.RestoreDirectory = True
                ofd.CheckFileExists = True
            End If

            Dim __safeDialogOwner297 As System.Windows.Forms.IWin32Window = SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
            If If(__safeDialogOwner297 IsNot Nothing, ofd.ShowDialog(__safeDialogOwner297), ofd.ShowDialog()) = DialogResult.OK Then
                If _fileList IsNot Nothing Then
                    AcceptFileList(ofd.FileNames)
                    Return
                End If
                _selectedFilePath = ofd.FileName
                Me.DialogResult = DialogResult.OK
                Me.Close()
            End If
        End Using
    End Sub

    Private Sub BrowseForFolder()
        Using fbd As New FolderBrowserDialog()
            fbd.Description = "Select a Folder"
            fbd.ShowNewFolderButton = True

            Dim __safeDialogOwner310 As System.Windows.Forms.IWin32Window = SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
            If If(__safeDialogOwner310 IsNot Nothing, fbd.ShowDialog(__safeDialogOwner310), fbd.ShowDialog()) = DialogResult.OK Then
                _selectedFilePath = fbd.SelectedPath
                Me.DialogResult = DialogResult.OK
                Me.Close()
            End If
        End Using
    End Sub

End Class
