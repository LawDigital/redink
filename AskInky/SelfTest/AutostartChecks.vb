' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.44 (BUG-19507): start with Windows. The registry is replaced here: nothing on this computer is read or written.
Imports AskInky

Partial Module Program
    Private Const InstalledExe As String = "C:\Users\p\AppData\Local\Programs\Red Ink\Ask Inky\AskInky.exe"
    Private Const PortableExe As String = "D:\Tools\AskInky\AskInky.exe"

    Private NotInheritable Class FakeAutostart
        Inherits Autostart
        Friend Own As String = InstalledExe
        Friend Installed As String = InstalledExe
        Friend InstalledExists As Boolean = True
        Friend Entry As String = Nothing
        Friend DefaultOn As Boolean = True
        Friend Refuses As Boolean
        Friend Changes As Integer

        Protected Overrides ReadOnly Property OwnPath As String
            Get
                Return Own
            End Get
        End Property
        Protected Overrides Function ReadInstalledPath() As String
            Return Installed
        End Function
        Protected Overrides Function InstalledFileExists(path As String) As Boolean
            Return InstalledExists
        End Function
        Protected Overrides Function ReadEntry() As String
            Return Entry
        End Function
        Protected Overrides Sub WriteEntry(command As String)
            If Refuses Then Throw New System.UnauthorizedAccessException()
            Entry = command : Changes += 1
        End Sub
        Protected Overrides Sub RemoveEntry()
            Entry = Nothing : Changes += 1
        End Sub
        Protected Overrides Function InstallerDefault() As Boolean
            Return DefaultOn
        End Function
    End Class

    Private Sub AutostartChecks()
        Dim ofInstalled As String = """" & InstalledExe & """ --autostart", ofPortable As String = """" & PortableExe & """ --autostart"
        Dim unset As Boolean? = Nothing, chosenOn As Boolean? = True, chosenOff As Boolean? = False

        ' ---- the installed copy: as before
        Dim p As New FakeAutostart()
        Check("autostart: installed, nothing chosen -> on, as the installer default says", p.AtStart(unset, False) AndAlso p.Entry = ofInstalled)
        p.AtStart(unset, False)
        Check("autostart: installed, entry is right -> not written again", p.Changes = 1)
        p = New FakeAutostart() With {.DefaultOn = False, .Entry = ofInstalled}
        Check("autostart: installed, installer default off -> no entry", p.AtStart(unset, False) AndAlso p.Entry Is Nothing)
        p = New FakeAutostart() With {.Entry = ofInstalled}
        Check("autostart: installed, switched off -> stays off at a start", p.AtStart(chosenOff, False) AndAlso p.Entry Is Nothing)
        p = New FakeAutostart() With {.Entry = ofPortable}
        Check("autostart: installed, entry names another copy -> its own again", p.AtStart(chosenOn, False) AndAlso p.Entry = ofInstalled)
        p = New FakeAutostart() With {.Own = InstalledExe.ToUpperInvariant()}
        Check("autostart: the installed copy is known in any spelling", p.IsInstalled())
        p = New FakeAutostart() With {.Refuses = True}
        Check("autostart: a refused entry is reported", Not p.Apply(True))

        ' ---- settings that can not be read
        For Each entry As String In {Nothing, ofInstalled}
            p = New FakeAutostart() With {.Entry = entry}
            Check("autostart: settings unreadable -> the entry stays as it is (" & If(entry Is Nothing, "off", "on") & ")", p.AtStart(unset, True) AndAlso p.Changes = 0)
        Next

        ' ---- a portable copy at its start
        For Each chosen As Boolean? In {unset, chosenOn, chosenOff}
            For Each entry As String In {Nothing, ofInstalled, ofPortable}
                For Each installedPath As String In {"", InstalledExe}
                    p = New FakeAutostart() With {.Own = PortableExe, .Installed = installedPath, .Entry = entry}
                    Check("autostart: portable start changes nothing (chosen " & If(chosen.HasValue, chosen.Value.ToString(), "nothing") & ", entry " & If(entry, "none") & ", installed " & (installedPath <> "") & ")",
                          p.AtStart(chosen, False) AndAlso p.Changes = 0)
                Next
            Next
        Next

        ' ---- the switch in a portable copy
        p = New FakeAutostart() With {.Own = PortableExe, .Installed = ""}
        Dim s As New AutostartSwitch(p, True)
        Dim shown As Boolean = s.View(chosenOn)
        Check("autostart: portable, no entry -> the switch shows off", Not shown)
        Dim saved As Boolean? = s.Read(False, chosenOn)
        Check("autostart: portable, switch not moved -> choice and entry unchanged", saved.HasValue AndAlso saved.Value AndAlso s.Apply(saved) AndAlso p.Changes = 0)
        saved = s.Read(True, chosenOn)
        Check("autostart: portable, switched on -> enters itself", saved.HasValue AndAlso saved.Value AndAlso s.Apply(saved) AndAlso p.Entry = ofPortable)

        p = New FakeAutostart() With {.Own = PortableExe, .Installed = ""}
        s = New AutostartSwitch(p, True) : s.View(unset)
        saved = s.Read(True, unset)                 ' moved, then "Verbindung testen": the page is filled again
        Check("autostart: portable, a moved switch survives a refill of the page", s.View(saved))
        saved = s.Read(False, saved)
        Check("autostart: portable, moved back -> as if never moved", Not saved.HasValue AndAlso s.Apply(saved) AndAlso p.Changes = 0)

        p = New FakeAutostart() With {.Own = PortableExe, .Entry = ofInstalled}
        s = New AutostartSwitch(p, True)
        Check("autostart: portable, installed copy starts with Windows -> the switch shows on", s.View(unset))
        Check("autostart: portable, switched on -> the entry of the installed copy stays", p.Apply(True) AndAlso p.Entry = ofInstalled AndAlso p.Changes = 0)
        saved = s.Read(False, unset)
        Check("autostart: portable, switched off -> off", saved.HasValue AndAlso Not saved.Value AndAlso s.Apply(saved) AndAlso p.Entry Is Nothing)
        p = New FakeAutostart() With {.Own = PortableExe, .Entry = ofInstalled, .InstalledExists = False}
        Check("autostart: portable, switched on, installed program is gone -> enters itself", p.Apply(True) AndAlso p.Entry = ofPortable)

        ' ---- the switch in the installed copy: as before
        p = New FakeAutostart() With {.Entry = ofInstalled}
        s = New AutostartSwitch(p, True)
        Check("autostart: installed, nothing chosen -> shows the entry", s.View(unset))
        saved = s.Read(True, unset)
        Check("autostart: installed, saved -> choice kept", saved.HasValue AndAlso saved.Value AndAlso s.Apply(saved) AndAlso p.Entry = ofInstalled)
        saved = s.Read(False, saved)
        Check("autostart: installed, switched off -> off", saved.HasValue AndAlso Not saved.Value AndAlso s.Apply(saved) AndAlso p.Entry Is Nothing)

        ' ---- the first sign-in does not show the switch
        For Each own As String In {InstalledExe, PortableExe}
            For Each chosen As Boolean? In {unset, chosenOn, chosenOff}
                p = New FakeAutostart() With {.Own = own}
                s = New AutostartSwitch(p, False) : s.View(chosen)
                saved = s.Read(True, chosen)
                Check("autostart: first sign-in saves and changes nothing (" & If(own = InstalledExe, "installed", "portable") & ", chosen " & If(chosen.HasValue, chosen.Value.ToString(), "nothing") & ")",
                      saved.HasValue = chosen.HasValue AndAlso saved.GetValueOrDefault() = chosen.GetValueOrDefault() AndAlso s.Apply(saved) AndAlso p.Changes = 0)
            Next
        Next
    End Sub
End Module
