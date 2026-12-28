' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ReadMailRibbon.vb
' Purpose: Offer message and clipboard actions on the Message tab of a read Inspector.
' Architecture: Mirror the Explorer command labels and visibility. Pass the originating
' Inspector to the shared dispatcher before any language prompt or asynchronous work.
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
        AddAction("InkyChat", "Inky Chat", "ContactUs")
        AddAction("Sumup", "Sum-up", "MessageDeliveryInformation")
        AddAction("PrimLang", "English", "TranslateMenu")
        AddAction("Translate", "Translate", "TranslateMenu")
        AddAction("QuickTranslate", "Quick Translate", "TranslateMenu")
        AddAction("Clipboard", "Clipboard to Text", "ConvertInkMenu")
        AddAction("MailMover", "Mail Mover", "SearchUpscopeToThisMailbox")
        AddAction("CheckPhishing", "Check Phishing", "ProtectDocument")
        AddAction("CalendarFromMail", "Create calendar item…", "")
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
        AddHandler button.Click,
            Sub(sender, args)
                If command = "InkyChat" Then
                    Globals.ThisAddIn.ShowMailChat(args?.Control?.Context, readWindow:=True)
                    Return
                End If
                Dim inspector = TryCast(args.Control.Context, Microsoft.Office.Interop.Outlook.Inspector)
                If inspector IsNot Nothing Then Globals.ThisAddIn.MainMenu(command, inspector)
            End Sub
        buttons.Add(command, button)
        menu.Items.Add(button)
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
        Dim explorerMenu = Globals.Ribbons.Ribbon2
        Dim sourceButtons As Microsoft.Office.Tools.Ribbon.RibbonButton() = {explorerMenu.RI_InkyChat, explorerMenu.RI_CalendarFromMail, explorerMenu.RI_Sumup, explorerMenu.RI_Primlang,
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
        availability.ApplyMenuIcon(menu, Global.SharedLibrary.SharedLibrary.SharedMethods.LogoType.Large)
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            RemoveHandler ConfigurationChanged, AddressOf RefreshCommands
            If availability IsNot Nothing Then availability.Dispose()
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
