' Ask Inky private per-user storage. All generated files live under this one root.
Friend NotInheritable Class StoragePaths
    Private Sub New()
    End Sub
    ' Set once by the self-test, before anything else, so that it never writes into the log or the session of an Ask Inky in use.
    Friend Shared Root As String = System.IO.Path.Combine(System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData), "AskInky")
End Class
