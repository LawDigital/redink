' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ReadMailRibbon.vb
' Purpose: Offer message and clipboard actions on the Message tab of a read Inspector.
' Architecture: Keep read-only Inky commands local to the Inspector. Mirror the other
' Explorer commands and pass the original window to the dispatcher.
' =============================================================================
Option Strict On

Public Class ReadMailRibbon
    Inherits Microsoft.Office.Tools.Ribbon.RibbonBase

    Private ReadOnly group As Microsoft.Office.Tools.Ribbon.RibbonGroup
    Private ReadOnly menu As Microsoft.Office.Tools.Ribbon.RibbonMenu
    Private ReadOnly buttons As New System.Collections.Generic.Dictionary(Of String, Microsoft.Office.Tools.Ribbon.RibbonButton)(System.StringComparer.OrdinalIgnoreCase)
    Private ReadOnly availability As OfficeStartupRibbon
    Private Shared Event ConfigurationChanged()

    Public Sub New()
        MyBase.New(Globals.Factory.GetRibbonFactory())
        Name = "ReadMailRibbon"
        RibbonType = "Microsoft.Outlook.Mail.Read"
        Dim tab = Factory.CreateRibbonTab()
        tab.Name = "ReadMailTab"
        tab.ControlId.ControlIdType = Microsoft.Office.Tools.Ribbon.RibbonControlIdType.Office
        tab.ControlId.OfficeId = "TabReadMessage"
        group = Factory.CreateRibbonGroup()
        group.Name = "ReadMailGroup"
        group.Label = "Red Ink"
        menu = Factory.CreateRibbonMenu()
        menu.Name = "ReadMailMenu"
        menu.Label = "Red Ink"
        menu.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge
        menu.ShowImage = True
        group.Items.Add(menu)
        tab.Groups.Add(group)
        Tabs.Add(tab)
        AddAction("Sumup", "Sum-up", "MessageDeliveryInformation")
        AddAction("PrimLang", "English", "TranslateMenu")
        AddAction("Translate", "Translate", "TranslateMenu")
        AddAction("QuickTranslate", "Quick Translate", "TranslateMenu")
        AddAction("Clipboard", "Clipboard to Text", "ConvertInkMenu")
        AddAction("MailMover", "Mail Mover", "SearchUpscopeToThisMailbox")
        AddAction("CheckPhishing", "Check Phishing", "ProtectDocument")
        AddAction("CalendarFromMail", "Create calendar item…", "")
        AddAction("InkyChat", "Inky Chat", "ContactUs")
        AddAction("InkyAuto", "Inky Auto", "SpellingAndGrammar")
        availability = New OfficeStartupRibbon(Factory, group, Nothing, AddressOf RefreshAfterStartup)
        AddHandler Me.Load, AddressOf OnRibbonLoad
        AddHandler ConfigurationChanged, AddressOf RefreshCommands
    End Sub

    Private Sub AddAction(command As String, labelText As String, imageId As String)
        Dim button = Factory.CreateRibbonButton()
        button.Name = "ReadMail" & command
        button.Label = labelText
        If command = "CalendarFromMail" Then
            button.Image = ThisAddIn.CalendarCommandImage
        Else
            button.OfficeImageId = imageId
        End If
        button.ShowImage = True
        Select Case command
            Case "InkyChat"
                button.ScreenTip = "Ask about this message or create a separate draft"
                AddHandler button.Click, AddressOf OpenReadChat
            Case "InkyAuto"
                ' The startup binding must save False. Never register an edit action.
                button.Enabled = False
                button.ScreenTip = "Open a draft to use Inky Auto"
            Case Else
                AddHandler button.Click,
                    Sub(sender, args)
                        Dim inspector = TryCast(args.Control.Context, Microsoft.Office.Interop.Outlook.Inspector)
                        If inspector IsNot Nothing Then Globals.ThisAddIn.MainMenu(command, inspector)
                    End Sub
        End Select
        buttons.Add(command, button)
        menu.Items.Add(button)
    End Sub

    Private Sub OpenReadChat(sender As System.Object, args As Microsoft.Office.Tools.Ribbon.RibbonControlEventArgs)
        If Not ThisAddIn.StartupCommandsAvailable OrElse Not buttons("InkyChat").Enabled Then Return
        Dim inspector = TryCast(If(args?.Control?.Context, Me.Context), Microsoft.Office.Interop.Outlook.Inspector)
        If inspector IsNot Nothing Then Globals.ThisAddIn.ShowMailChat(inspector, readWindow:=True)
    End Sub

    ' Simple mode retains both commands. Explicit administrative exclusions
    ' use the same identifiers and captions as the two Task menus.
    Private Sub RefreshInkyCommands()
        Dim blocked As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.OrdinalIgnoreCase)
        For Each name As System.String In Ribbon2.SplitRibbonControlNames(ThisAddIn.INI_MenuBlock)
            blocked.Add(name.Trim())
        Next
        For Each command As System.String In {"InkyChat", "InkyAuto"}
            Dim button = buttons(command)
            button.Visible = Not blocked.Contains("RI_" & command) AndAlso Not blocked.Contains("_RI_" & command) AndAlso
                Not blocked.Contains(button.Name) AndAlso Not blocked.Contains(button.Label)
            button.Enabled = button.Visible AndAlso (command = "InkyChat")
        Next
    End Sub

    Friend Shared Sub NotifyConfigurationChanged()
        RaiseEvent ConfigurationChanged()
    End Sub

    Private Sub OnRibbonLoad(sender As Object, args As Microsoft.Office.Tools.Ribbon.RibbonUIEventArgs)
        RefreshCommands()
    End Sub

    Private Function RefreshAfterStartup() As System.Threading.Tasks.Task
        RefreshCommands()
        Return System.Threading.Tasks.Task.CompletedTask
    End Function

    Private Sub RefreshCommands()
        If Not ThisAddIn.StartupCommandsAvailable Then Return
        RefreshInkyCommands()
        availability.ApplyMenuIcon(menu, Global.SharedLibrary.SharedLibrary.SharedMethods.LogoType.Large)
        Dim explorerMenu = Globals.Ribbons.Ribbon2
        If explorerMenu Is Nothing Then Return
        Dim sourceButtons As Microsoft.Office.Tools.Ribbon.RibbonButton() = {explorerMenu.RI_CalendarFromMail, explorerMenu.RI_Sumup, explorerMenu.RI_Primlang,
                                               explorerMenu.RI_Translate, explorerMenu.RI_QuickTranslate,
                                               explorerMenu.RI_Clipboard, explorerMenu.RI_MailMover, explorerMenu.RI_CheckPhishing}
        For Each source In sourceButtons
            Dim command = source.Name.Substring(3)
            Dim button = buttons(command)
            button.Label = source.Label
            button.Visible = source.Visible
            button.ScreenTip = If(command.Equals("MailMover", System.StringComparison.OrdinalIgnoreCase),
                                  "Review where to move this message using your filing rules", source.ScreenTip)
        Next
        menu.Visible = explorerMenu.Menu1.Visible AndAlso explorerMenu.Group1.Visible
        menu.ScreenTip = explorerMenu.Menu1.ScreenTip
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            RemoveHandler ConfigurationChanged, AddressOf RefreshCommands
            If availability IsNot Nothing Then availability.Dispose()
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
