' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' Local admission only. No DNS, MIME reconstruction, key handling or signature verification.
' Trust prerequisite: the receiving infrastructure must remove untrusted copies of its own
' authentication results and protect Exchange organization headers on every ingress path.
Option Explicit On
Option Strict On
Option Infer On

Partial Public Class ThisAddIn

    Private Const AP_ExchangeVerifier As System.String = "Exchange"

    Private Shared Function IsAPAuthDomain(value As System.String) As System.Boolean
        If System.String.IsNullOrEmpty(value) OrElse value.Length > 253 Then Return False
        For Each part As System.String In value.Split("."c)
            If part.Length < 1 OrElse part.Length > 63 OrElse part(0) = "-"c OrElse part(part.Length - 1) = "-"c Then Return False
            If System.Text.RegularExpressions.Regex.IsMatch(part, "[^A-Za-z0-9-]") Then Return False
        Next
        Return value.Contains(".")
    End Function

    Private Shared Function APAuthMailboxDomain(address As System.String) As System.String
        If System.String.IsNullOrEmpty(address) OrElse address.Length > 254 Then Return ""
        Dim at As System.Int32 = address.IndexOf("@"c)
        If at < 1 OrElse at > 64 OrElse address.LastIndexOf("@"c) <> at Then Return ""
        Dim local As System.String = address.Substring(0, at)
        If local(0) = "."c OrElse local(at - 1) = "."c OrElse local.Contains("..") OrElse
            System.Text.RegularExpressions.Regex.IsMatch(local, "[^a-zA-Z0-9.!#$%&'*+/=?^_{}|~-]") Then Return ""
        Dim domain As System.String = address.Substring(at + 1)
        Return If(IsAPAuthDomain(domain), domain.ToLowerInvariant(), "")
    End Function

    ' The display label is not an identity. Accept ordinary directory punctuation
    ' without accepting a list, second address, group or unbalanced quoting.
    Private Shared Function APHeaderSenderMatches(value As System.String, address As System.String,
            internalDirectory As System.Boolean) As System.Boolean
        If System.String.Equals(value, address, System.StringComparison.OrdinalIgnoreCase) Then Return True
        Dim start = value.IndexOf("<"c)
        If start < 0 OrElse Not value.EndsWith(">", System.StringComparison.Ordinal) Then Return False
        Dim mailbox = value.Substring(start + 1, value.Length - start - 2).Trim()
        If Not mailbox.Equals(address, System.StringComparison.OrdinalIgnoreCase) Then Return False
        Dim display = value.Substring(0, start).Trim()
        Dim quoted = False, escaped = False, depth = 0, separator = -1
        For i As System.Int32 = 0 To display.Length - 1
            Dim ch = display(i)
            If ch = "<"c OrElse ch = ">"c OrElse ch = "@"c OrElse
               (System.Char.IsControl(ch) AndAlso ch <> Microsoft.VisualBasic.ChrW(9)) Then Return False
            If escaped Then
                escaped = False
            ElseIf ch = "\"c AndAlso (quoted OrElse depth > 0) Then
                escaped = True
            ElseIf ch = """"c AndAlso depth = 0 Then
                quoted = Not quoted
            ElseIf Not quoted Then
                Select Case ch
                    Case "("c
                        depth += 1
                        If depth > 12 Then Return False
                    Case ")"c
                        depth -= 1
                        If depth < 0 Then Return False
                    Case ","c
                        If depth > 0 Then Continue For
                        If Not internalDirectory OrElse separator >= 0 OrElse i = 0 OrElse i = display.Length - 1 Then Return False
                        separator = i
                    Case ";"c, ":"c, "\"c
                        If depth = 0 Then Return False
                End Select
            End If
        Next
        Return Not quoted AndAlso Not escaped AndAlso depth = 0
    End Function

    ' Remove comments, including nested/escaped ones. Quoted values remain opaque:
    ' a string inside a reason or comment can never supply another result or property.
    Private Shared Function APAuthClauses(value As System.String) As System.String()
        If value.Length = 0 OrElse value.Length > 32768 Then Return Nothing
        Dim result As New System.Text.StringBuilder()
        Dim depth As System.Int32 = 0
        Dim escaped As System.Boolean = False
        Dim quoted As System.Boolean = False
        For Each ch As System.Char In value
            If escaped Then
                escaped = False
            ElseIf (depth > 0 OrElse quoted) AndAlso ch = "\"c Then
                escaped = True
            ElseIf depth = 0 AndAlso ch = """"c Then
                quoted = Not quoted
                If quoted Then result.Append("?"c)
            ElseIf quoted Then
                Continue For
            ElseIf ch = "("c Then
                depth += 1
                If depth > 12 Then Return Nothing
                result.Append(" "c)
            ElseIf ch = ")"c Then
                depth -= 1
                If depth < 0 Then Return Nothing
            ElseIf depth = 0 Then
                If ch < " "c AndAlso ch <> Microsoft.VisualBasic.ChrW(9) Then Return Nothing
                result.Append(ch)
            End If
        Next
        If depth <> 0 OrElse quoted OrElse escaped Then Return Nothing
        Return result.ToString().Split(";"c)
    End Function

    Private Shared Function APAuthProperty(clause As System.String, key As System.String) As System.String
        Dim hits As System.Text.RegularExpressions.MatchCollection =
            System.Text.RegularExpressions.Regex.Matches(clause, "(?:^|[ \t])" & System.Text.RegularExpressions.Regex.Escape(key) & "[ \t]*=[ \t]*([^ \t]*)")
        Return If(hits.Count = 1, hits(0).Groups(1).Value, "")
    End Function

    ' Pure decision function. Only the selected receiver's assertion is authoritative.
    Private Shared Function EvaluateAPMailAuthentication(headers As System.String, sender As System.String,
            verifier As System.String, exchangeStore As System.Boolean, directorySender As System.Boolean,
            localMailbox As System.String, ByRef reason As System.String) As System.Boolean
        reason = "missing or invalid transport headers"
        If System.String.IsNullOrWhiteSpace(headers) OrElse headers.Length > 262144 OrElse headers.IndexOf(Microsoft.VisualBasic.ChrW(0)) >= 0 Then Return False
        Dim domain As System.String = APAuthMailboxDomain(sender)
        reason = "Outlook could not resolve the sender to an SMTP address"
        If domain.Length = 0 Then Return False
        Dim exchange = System.String.Equals(verifier, AP_ExchangeVerifier, System.StringComparison.OrdinalIgnoreCase)
        Dim internalDirectory As System.Boolean = False
        Dim markedInternal As System.Boolean = False
        If exchange Then
            reason = "Exchange mode requires an Exchange mailbox"
            If Not exchangeStore Then Return False
            Dim origin = ReadTransportHeaderValues(headers, "X-MS-Exchange-Organization-AuthAs")
            reason = "missing or ambiguous Exchange authentication marker (AuthAs)"
            If origin.Count <> 1 Then Return False
            markedInternal = origin(0).Equals("Internal", System.StringComparison.OrdinalIgnoreCase)
            If Not markedInternal AndAlso Not origin(0).Equals("Anonymous", System.StringComparison.OrdinalIgnoreCase) Then Return False
            internalDirectory = markedInternal AndAlso directorySender
        Else
            reason = "invalid or unbound authentication service"
            If Not IsAPAuthDomain(verifier) OrElse APAuthMailboxDomain(localMailbox).Length = 0 Then Return False
        End If
        Dim fromFields = ReadTransportHeaderValues(headers, "From")
        Dim senderFields = ReadTransportHeaderValues(headers, "Sender")
        reason = "multiple From or Sender headers"
        If fromFields.Count > 1 OrElse senderFields.Count > 1 Then Return False
        reason = "the From address is ambiguous or differs from the Outlook sender"
        If fromFields.Count = 1 AndAlso Not APHeaderSenderMatches(fromFields(0), sender, internalDirectory) Then Return False
        reason = "the Sender address is ambiguous or differs from the Outlook sender"
        If senderFields.Count = 1 AndAlso Not APHeaderSenderMatches(senderFields(0), sender, internalDirectory) Then Return False
        If internalDirectory Then
            reason = "authenticated internal Exchange sender"
            Return True
        End If

        reason = "missing From field"
        If fromFields.Count <> 1 Then Return False
        Dim fields = ReadTransportHeaderValues(headers, "Authentication-Results")
        reason = If(markedInternal, "internal marker present but Exchange directory sender unavailable and no clear DKIM result",
            "missing or ambiguous receiver authentication results")
        If fields.Count = 0 OrElse fields.Count > 32 OrElse (exchange AndAlso fields.Count <> 1) Then Return False
        Dim selected As System.String() = Nothing
        For Each field As System.String In fields
            Dim parts As System.String() = APAuthClauses(field)
            If parts Is Nothing OrElse parts.Length < 2 Then Return False
            Dim issuer As System.String = parts(0).Trim()
            If exchange Then
                ' Microsoft 365 stamps a method first, without an RFC 8601 authserv-id.
                If Not System.Text.RegularExpressions.Regex.IsMatch(issuer.ToLowerInvariant(), "\A(?:spf|dkim|dmarc)[ \t]*=") Then Return False
            ElseIf Not issuer.Equals(verifier, System.StringComparison.OrdinalIgnoreCase) Then
                Continue For
            End If
            If selected IsNot Nothing Then Return False
            selected = parts
        Next
        If selected Is Nothing Then Return False
        Dim aligned As System.Boolean = False
        Dim authenticated As System.Boolean = False
        Dim fromChecks As System.Int32 = 0
        Dim authChecks As System.Int32 = 0
        Dim dkimSeen As System.Boolean = False
        For i As System.Int32 = If(exchange, 0, 1) To selected.Length - 1
            Dim clause As System.String = selected(i).Trim().ToLowerInvariant()
            If clause.Length = 0 Then Continue For
            Dim method = System.Text.RegularExpressions.Regex.Match(clause, "\A([a-z][a-z0-9_-]*)[ \t]*=[ \t]*([a-z][a-z0-9_-]*)(?=[ \t]|\z)")
            If Not method.Success Then Return False
            Dim passed As System.Boolean = method.Groups(2).Value = "pass"
            Select Case method.Groups(1).Value
                Case "dkim"
                    If passed Then
                        dkimSeen = True
                        If APAuthProperty(clause, "header.d") = domain Then aligned = True
                    End If
                Case "dmarc"
                    fromChecks += 1
                    If exchange AndAlso (fromChecks > 1 OrElse APAuthProperty(clause, "header.from") <> domain) Then
                        reason = "inconsistent receiver From identity"
                        Return False
                    End If
                Case "auth"
                    authChecks += 1
                    authenticated = Not exchange AndAlso passed AndAlso APAuthMailboxDomain(localMailbox) = domain AndAlso
                        APAuthProperty(clause, "smtp.auth").Equals(sender, System.StringComparison.OrdinalIgnoreCase)
            End Select
        Next
        If authenticated AndAlso authChecks = 1 Then
            reason = "authenticated internal mailbox"
            Return True
        End If
        If exchange AndAlso fromChecks <> 1 Then
            reason = "Exchange result lacks a From domain"
            Return False
        End If
        If aligned Then
            reason = "DKIM passed for the sender domain"
            Return True
        End If
        reason = If(dkimSeen, "DKIM signer does not match the sender domain", "no verified DKIM or internal origin")
        Return False
    End Function

    Private Shared Function APAuthenticationSummary(config As AutoPilotConfig) As System.String
        If Not config.RequireAuthenticatedMail AndAlso Not config.LogMailAuthentication Then Return "Mail authentication off"
        Return "Mail authentication " & If(config.RequireAuthenticatedMail, "required", "monitor only") &
            " (" & If(config.MailAuthVerifier = AP_ExchangeVerifier, "Exchange", "named receiver") & ")"
    End Function

    Private Function APAuthenticationActive() As System.Boolean
        Return _apConfig IsNot Nothing AndAlso (_apConfig.RequireAuthenticatedMail OrElse _apConfig.LogMailAuthentication)
    End Function

    ' All callers run on the Outlook UI thread. Inspect only transport and sender metadata.
    Private Function AdmitAPMail(mi As Microsoft.Office.Interop.Outlook.MailItem, ByRef sender As System.String,
                                 ByRef headers As System.String, report As System.Boolean) As System.Boolean
        Dim policy = _apConfig
        If policy Is Nothing OrElse Not (policy.RequireAuthenticatedMail OrElse policy.LogMailAuthentication) Then Return True
        Dim valid As System.Boolean = False
        Dim reason As System.String = "mail authentication metadata unavailable"
        Dim folder As Microsoft.Office.Interop.Outlook.MAPIFolder = Nothing
        Dim store As Microsoft.Office.Interop.Outlook.Store = Nothing
        Dim entry As Microsoft.Office.Interop.Outlook.AddressEntry = Nothing
        Dim user As Microsoft.Office.Interop.Outlook.ExchangeUser = Nothing
        Dim properties As Microsoft.Office.Interop.Outlook.PropertyAccessor = Nothing
        Try
            headers = ReadAutoPilotTransportHeaders(mi)
            Dim directorySender As System.Boolean = False
            sender = If(mi.SenderEmailAddress, "").Trim()
            If System.String.Equals(mi.SenderEmailType, "EX", System.StringComparison.OrdinalIgnoreCase) Then
                entry = mi.Sender
                If entry IsNot Nothing Then
                    Dim entryType = entry.AddressEntryUserType
                    Dim isUser = entryType = Microsoft.Office.Interop.Outlook.OlAddressEntryUserType.olExchangeUserAddressEntry OrElse
                        entryType = Microsoft.Office.Interop.Outlook.OlAddressEntryUserType.olExchangeRemoteUserAddressEntry
                    Dim smtp As System.String = ""
                    Try
                        user = entry.GetExchangeUser()
                        If user IsNot Nothing Then smtp = If(user.PrimarySmtpAddress, "").Trim()
                    Catch ex As System.Runtime.InteropServices.COMException
                        ' Some address books expose only the entry SMTP property.
                    End Try
                    If isUser AndAlso APAuthMailboxDomain(smtp).Length = 0 Then
                        properties = entry.PropertyAccessor
                        For Each propertyTag As System.String In {"0x39FE001F", "0x39FE001E"}
                            Try
                                smtp = System.Convert.ToString(properties.GetProperty("http://schemas.microsoft.com/mapi/proptag/" & propertyTag)).Trim()
                                If APAuthMailboxDomain(smtp).Length > 0 Then Exit For
                            Catch ex As System.Runtime.InteropServices.COMException
                                ' Missing Unicode property. Try the ANSI property on the same directory entry.
                            End Try
                        Next
                    End If
                    If APAuthMailboxDomain(smtp).Length > 0 Then
                        sender = smtp
                        directorySender = isUser
                    End If
                End If
            End If
            Dim exchangeStore As System.Boolean = False
            Dim mailbox As System.String = ""
            If System.String.Equals(policy.MailAuthVerifier, AP_ExchangeVerifier, System.StringComparison.OrdinalIgnoreCase) Then
                folder = TryCast(mi.Parent, Microsoft.Office.Interop.Outlook.MAPIFolder)
                If folder IsNot Nothing Then store = folder.Store
                If store IsNot Nothing Then
                    Select Case store.ExchangeStoreType
                        Case Microsoft.Office.Interop.Outlook.OlExchangeStoreType.olPrimaryExchangeMailbox,
                             Microsoft.Office.Interop.Outlook.OlExchangeStoreType.olExchangeMailbox,
                             Microsoft.Office.Interop.Outlook.OlExchangeStoreType.olAdditionalExchangeMailbox
                            exchangeStore = True
                    End Select
                End If
            Else
                mailbox = ScanMailbox(mi)
                If Not System.String.Equals(policy.MailAuthMailbox, mailbox, System.StringComparison.OrdinalIgnoreCase) Then mailbox = ""
            End If
            valid = EvaluateAPMailAuthentication(headers, sender, policy.MailAuthVerifier, exchangeStore, directorySender, mailbox, reason)
        Catch ex As System.Exception
            reason = "metadata check failed"
            valid = False
        Finally
            ReleaseAutoPilotOutlookReference(properties)
            ReleaseAutoPilotOutlookReference(user)
            ReleaseAutoPilotOutlookReference(entry)
            ReleaseAutoPilotOutlookReference(store)
            ReleaseAutoPilotOutlookReference(folder)
        End Try
        If report AndAlso (policy.LogMailAuthentication OrElse Not valid) Then
            ApDashboardLog("Mail authentication " & If(valid, "PASS", If(policy.RequireAuthenticatedMail, "SKIP", "WOULD SKIP")) &
                " - " & reason, If(valid, "step", "warn"))
        End If
        Return valid OrElse Not policy.RequireAuthenticatedMail
    End Function

    Private Function APCheckOriginal(mi As Microsoft.Office.Interop.Outlook.MailItem, Optional report As System.Boolean = False,
                                     Optional expectedSender As System.String = Nothing) As System.Boolean
        If Not APAuthenticationActive() Then Return True
        Dim address As System.String = Nothing
        Dim raw As System.String = Nothing
        If Not AdmitAPMail(mi, address, raw, report) Then Return False
        Return Not _apConfig.RequireAuthenticatedMail OrElse expectedSender Is Nothing OrElse
            System.String.Equals(expectedSender, address, System.StringComparison.OrdinalIgnoreCase)
    End Function
End Class
