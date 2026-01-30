<%

				Set cdoMessage=CreateObject("CDO.Message")
'o				CDOMail.From		= emailFrom
				cdoMessage.From="cli@connectiveleadership.com"
'o				CDOMail.To			= emailTo
'response.write "emailTo=" & emailTo 'jwdelno
				cdoMessage.To="michael.chiarchiaro@gmail.com"
	'			CDOMail.Bcc			= application("adminEmail") ' "kmcdosyss@reliefintheworld.com"
				
'o				CDOMail.Subject		= emailSubject
				cdoMessage.Subject=emailSubject
'o				CDOMail.Body		= emailMessage ' emailMessage
'o				CDOMail.BodyFormat	= emailBodyFormat ' Body 0 HTML : 1 for Plain text
				cdoMessage.HTMLBody="test of authenticated mail"
'?				CDOMail.MailFormat	= 0 ' MIME format - must set for Outlook
'?				CDOMail.Importance	= 1 ' (0=Low, 1=Normal, 2=High)
'?				CDOMail.Value("X-Mailer") = "CDONTS " & application("companyInitials") & " Emailer" ' 1/12/7 - helps with spam filters
				schema="http://schemas.microsoft.com/cdo/configuration/"
				cdoMessage.Configuration.Fields.Item (schema & "sendusing") = 2 'SMTP Network
				cdoMessage.Configuration.Fields.Item (schema & "smtpserver") = "localhost" 'Name or IP of remote SMTP server
				cdoMessage.Configuration.Fields.Item (schema & "smtpserverport") = 25 'Server port
				cdoMessage.Configuration.Fields.Item (schema & "smtpauthenticate") = 1 ''Authentication
				cdoMessage.Configuration.Fields.Item (schema & "smtpusessl") = False ''SSL Email
				cdoMessage.Configuration.Fields.Item (schema & "smtpconnectiontimeout") = 60 'SMTP Timeout
				cdoMessage.Configuration.Fields.Item (schema & "sendusername") = "test" 'User Name
				cdoMessage.Configuration.Fields.Item (schema & "sendpassword") = "asdf" ''User Password
				cdoMessage.Configuration.Fields.Update 'Update Configuration
				cdoMessage.Send
				sendEmail = true 'jw? default it for now because cdo doesn't provide an easy way to validating the email
				
'o				if CDOMail.Send then
'o					sendEmail = false ' bad email
'o				else
'o					sendEmail = true
'o				end if
'o				Set CDOMail = Nothing
				set cdoMessage=nothing


%>