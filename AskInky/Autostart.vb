' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: Autostart.vb
' Purpose: Start Ask Inky automatically at Windows sign-in, per user, as set in the settings.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). P18 W367 (DARO UID 569): one value "Ask Inky" in HKCU\...\Run, no admin rights.
' The installer writes the same value for a per-user installation and removes it on uninstall; the installed Ask Inky
' keeps it in line with the setting "Mit Windows starten" (default on) and with its current location.
' 2.1.44 (BUG-19507): a portable copy never enters itself when it starts, only when the person uses the switch, and it
' never takes over the entry of an installed copy. The rules stand here, apart from the registry (RegistryAutostart).
Friend MustInherit Class Autostart
    Friend Shared ReadOnly Current As Autostart = New RegistryAutostart()

    ' ---- the places a rule reads or changes (the self-test replaces all of them)
    Protected MustOverride ReadOnly Property OwnPath As String              ' this running AskInky.exe
    Protected MustOverride Function ReadInstalledPath() As String           ' the EXE the installer put there, "" = none
    Protected MustOverride Function InstalledFileExists(path As String) As Boolean
    Protected MustOverride Function ReadEntry() As String                   ' Nothing = no entry
    Protected MustOverride Sub WriteEntry(command As String)
    Protected MustOverride Sub RemoveEntry()
    Protected MustOverride Function InstallerDefault() As Boolean

    Friend Shared Function CommandFor(path As String) As String
        Return """" & path & """ " & Program.AutostartArgument
    End Function

    ' This copy is the installed one. Unknown counts as portable: then Ask Inky changes nothing by itself.
    Friend Function IsInstalled() As Boolean
        Try
            Dim installed As String = ReadInstalledPath()
            Return Not String.IsNullOrWhiteSpace(installed) AndAlso
                String.Equals(System.IO.Path.GetFullPath(installed), System.IO.Path.GetFullPath(OwnPath), System.StringComparison.OrdinalIgnoreCase)
        Catch ex As System.Exception
            ClientLog.Write("autostart.installed.read.failed", ex)
            Return False
        End Try
    End Function

    Friend Function IsEnabled() As Boolean
        Try
            Return ReadEntry() IsNot Nothing
        Catch
            Return False
        End Try
    End Function

    ' At every start. chosen = what the settings say, Nothing = not chosen yet: then the installer default, without writing
    ' config.json (an early config.json would end the first-run setup).
    ' settingsUnreadable: nobody knows what the person chose, so the entry stays as it is.
    Friend Function AtStart(chosen As Boolean?, settingsUnreadable As Boolean) As Boolean
        If settingsUnreadable OrElse Not IsInstalled() Then Return True
        Return Apply(If(chosen.HasValue, chosen.Value, InstallerDefault()))
    End Function

    ' Writes or removes the per-user Run value. Returns False when the registry refused it.
    Friend Function Apply(enabled As Boolean) As Boolean
        Try
            Dim entry As String = ReadEntry()
            If enabled Then
                Dim command As String = CommandFor(OwnPath)
                If String.Equals(entry, command, System.StringComparison.OrdinalIgnoreCase) Then Return True
                If Not IsInstalled() AndAlso StartsInstalledCopy(entry) Then Return True      ' Ask Inky starts with Windows already
                WriteEntry(command)
                ClientLog.Write("autostart.enabled")
            ElseIf entry IsNot Nothing Then
                RemoveEntry()
                ClientLog.Write("autostart.disabled")
            End If
            Return True
        Catch ex As System.Exception
            ClientLog.Write("autostart.apply.failed", ex)
            Return False
        End Try
    End Function

    Private Function StartsInstalledCopy(entry As String) As Boolean
        If String.IsNullOrEmpty(entry) Then Return False
        Dim installed As String = ReadInstalledPath()
        Return Not String.IsNullOrWhiteSpace(installed) AndAlso InstalledFileExists(installed) AndAlso
            String.Equals(entry, CommandFor(installed), System.StringComparison.OrdinalIgnoreCase)
    End Function
End Class

' The switch "Mit Windows starten" of one settings window. seen = False: the first sign-in does not show it, so nothing
' is saved and nothing is changed.
Friend NotInheritable Class AutostartSwitch
    Private ReadOnly place As Autostart
    Private ReadOnly seen As Boolean
    Private ReadOnly installed As Boolean
    Private known As Boolean
    Private before As Boolean?       ' the saved choice when the window opened
    Private original As Boolean      ' what the switch showed then
    Private current As Boolean       ' what it shows now

    Friend Sub New(place As Autostart, seen As Boolean)
        Me.place = place
        Me.seen = seen
        installed = place.IsInstalled()
    End Sub

    ' For the page. A portable copy shares its settings with an installed one, so it shows what Windows really does.
    Friend Function View(chosen As Boolean?) As Boolean
        If Not known Then
            before = chosen
            original = If(installed AndAlso chosen.HasValue, chosen.Value, place.IsEnabled())
            current = original
            known = True
        End If
        Return current
    End Function

    ' From the page: the choice to save.
    Friend Function Read(input As Boolean, chosen As Boolean?) As Boolean?
        If Not seen Then Return chosen
        View(chosen)
        current = input
        If installed OrElse current <> original Then Return current
        Return before
    End Function

    ' After saving. A portable copy changes something only when the person moved the switch.
    Friend Function Apply(chosen As Boolean?) As Boolean
        If Not seen OrElse Not chosen.HasValue Then Return True
        If Not installed AndAlso (Not known OrElse current = original) Then Return True
        Return place.Apply(chosen.Value)
    End Function
End Class

Friend NotInheritable Class RegistryAutostart
    Inherits Autostart
    Private Const RunKey As String = "Software\Microsoft\Windows\CurrentVersion\Run"
    Private Const ValueName As String = "Ask Inky"

    Protected Overrides ReadOnly Property OwnPath As String
        Get
            Return System.Environment.ProcessPath
        End Get
    End Property

    ' Written by the per-user MSI (Setup\Package.wxs, component AskInkyExe), removed on uninstall.
    Protected Overrides Function ReadInstalledPath() As String
        Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey("Software\Red Ink\AskInky\Install", False)
            If key Is Nothing Then Return ""
            Return System.Convert.ToString(key.GetValue("Executable"), System.Globalization.CultureInfo.InvariantCulture)
        End Using
    End Function

    Protected Overrides Function InstalledFileExists(path As String) As Boolean
        Return System.IO.File.Exists(path)
    End Function

    Protected Overrides Function ReadEntry() As String
        Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(RunKey, False)
            Dim value As Object = If(key Is Nothing, Nothing, key.GetValue(ValueName))
            Return If(value Is Nothing, Nothing, System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture))
        End Using
    End Function

    Protected Overrides Sub WriteEntry(command As String)
        Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(RunKey, True)
            key.SetValue(ValueName, command, Microsoft.Win32.RegistryValueKind.String)
        End Using
    End Sub

    Protected Overrides Sub RemoveEntry()
        Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(RunKey, True)
            If key IsNot Nothing Then key.DeleteValue(ValueName, False)
        End Using
    End Sub

    ' Default for a new installation: an admin policy (GPO/Intune, StartWithWindowsDefault under Software\Policies),
    ' else the installer's choice (MSI property AUTOSTART, written by the per-user MSI under HKCU\Software\Red Ink\AskInky),
    ' otherwise on. 2.0.2 (DARO UID 571): the installer no longer writes under Software\Policies.
    Protected Overrides Function InstallerDefault() As Boolean
        For Each location As System.Tuple(Of Microsoft.Win32.RegistryKey, String) In {
                System.Tuple.Create(Microsoft.Win32.Registry.LocalMachine, "Software\Policies\Red Ink\AskInky"),
                System.Tuple.Create(Microsoft.Win32.Registry.CurrentUser, "Software\Policies\Red Ink\AskInky"),
                System.Tuple.Create(Microsoft.Win32.Registry.CurrentUser, "Software\Red Ink\AskInky")}
            Try
                Using key As Microsoft.Win32.RegistryKey = location.Item1.OpenSubKey(location.Item2, False)
                    If key Is Nothing Then Continue For
                    Dim value As Object = key.GetValue("StartWithWindowsDefault")
                    If value IsNot Nothing Then Return Not String.Equals(System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture).Trim(), "0", System.StringComparison.Ordinal)
                End Using
            Catch ex As System.Exception
                ClientLog.Write("autostart.default.read.failed", ex)
            End Try
        Next
        Return True
    End Function
End Class
