<%
	function parseEmail(emailAddress) ' 6/6/2004
		validEmail = true
		if isNull(emailAddress) then emailAddress = ""
		emailAddress = trim(emailAddress) ' remove leading and trailing space characters
		for c = 1 to len(emailAddress)' search for valid email address characters
			charCode = mid(emailAddress,c,1)
			if not isNull(charCode) and charCode <> "" then
				charCode = asc(charCode)' keep only numbers and letters, -, @, _, and .
				if not validEmail then exit for' invalid - no need to continue loop
				if charCode < 48 then validEmail = false ' numbers chrs 48 - 57
				if charCode > 58 and charCode < 65 then validEmail = false ' letters chrs 65 - 90
				if charCode > 90 and charCode < 97 then validEmail = false ' lowercase letters chrs 97 - 122
				if charCode > 122 then validEmail = false
				if charCode = 45 then validEmail = true ' -
				if charCode = 46 then validEmail = true ' .
				if charCode = 64 then validEmail = true ' @
				if charCode = 95 then validEmail = true ' _
			end if
			
			if not validEmail then exit for
		next
		
		if inStr(emailAddress,"@") < 2 then validEmail = false' @ required
		if inStr(emailAddress,".") < 2 then validEmail = false' . required
		if inStr(emailAddress,".") = len(emailAddress) then validEmail = false' . cannot be at end
		
		if validEmail then parseEmail = emailAddress else parseEmail = null
		parseEmail=emailAddress 'jwdel
	end function

	function sendEmail(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
'		4/20/2006, 2/14/2007
'		Response.Write("<br>emailTo=" & emailTo & " : emailFrom=" & emailFrom )
'		update function sendEmail2() in emailer_create.asp also
'		if session("onWeb") then
			if not isNull(parseEmail(emailTo)) then 
				response.write "<p>email ok"
				Const cdoSendUsingPickup = 1
				Set objCDO = Server.CreateObject("CDO.Message")
'				set CDOMail = CreateObject("CDONTS.NewMail")'++++++  MS CDONTS email system
				objCDO.From			= emailFrom
				objCDO.To			= emailTo
'	'			CDOMail.Bcc			= application("adminEmail") ' "kmobjCDOs@reliefintheworld.com"
				objCDO.cc			= emailFrom
				objCDO.bcc			= emailFrom
'				
				objCDO.Subject		= emailSubject
'				objCDO.TextBody		= emailMessage '
				objCDO.HTMLBody		= "<b>" & emailMessage & "</b>" 
'				objCDO.CreateMHTMLBody "http://www.w3schools.com/asp/" 'send web page
'				objCDO.AddAttachment "c:\mydocuments\test.txt" 'send attachment
				set objCDOConf = Server.CreateObject("CDO.Configuration")
				with objCDOConf
				.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/sendusing")=cdoSendUsingPickup
				'.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpserver")="smtp.server.com" 'SMTP server
				'.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpserverport")=25 'Server port
				'.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserverpickupdirectory") = "c:\inetpub\mailroot\pickup"
				.Fields.Update
				end with
				'objCDO.Send
				'response.write "<p>cr=" & cr
'				CDOMail.BodyFormat	= emailBodyFormat ' Body 0 HTML : 1 for Plain text
'				CDOMail.MailFormat	= 0 ' MIME format - must set for Outlook
'				CDOMail.Importance	= 1 ' (0=Low, 1=Normal, 2=High)
'				CDOMail.Value("X-Mailer") = "CDONTS " & application("companyInitials") & " Emailer" ' 1/12/7 - helps with spam filters
'				
'				if CDOMail.Send then
'					sendEmail = false ' bad email
'				else
'					sendEmail = true
'				end if
'				Set CDOMail = Nothing
				Set objCDOConf = Nothing
				Set objCDO = Nothing
			end if
'		else ' running locally
'			sendEmail = true
'		end if ' session("onWeb")
	end function
	
	function sendEmail2(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
		Const cdoAnonymous = 0 'Do not authenticate
		Const cdoBasic = 1 'basic (clear-text) authentication
		Const cdoNTLM = 2 'NTLM
		Dim ObjMail
		Dim objConfig
		Set objConfig = CreateObject("CDO.Configuration")
		response.write "<p>email2 ok"

		'Configuration:
'		objConfig.Fields(cdoSendUsingMethod) = 2 'cdoSendUsingPort
		'objConfig.Fields(cdoSMTPServer) = "localhost"
		'objConfig.Fields(cdoSMTPServerPort) = 25
		'objConfig.Fields(cdoSMTPAuthenticate) = cdoBasic

		'Update configuration line 130
'		objConfig.Fields.Update
'		Set objMail.Configuration = objConfig

'		Set ObjMail = CreateObject("CDO.Message")
'		ObjMail.From = emailFrom
'		ObjMail.To = emailTo
'		ObjMail.Subject = emailSubject
'		ObjMail.TextBody = emailMessage

		'-- Fire off the email message
		'ObjMail.Send
		Set ObjMail = Nothing
		Set objConfig = Nothing 
		sendEmail2 = false
	end function
	
	function sendEmail3(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
		'Send using authentication against a remote server with a file attachment and return receipt and
		'delivery disposition notification requests. In order to use the Delivery Status Notifications (Return
		'Receipt and Delivery Disposition requests) we need to create a reference to the CDO Configuration
		'object in addition to the CDO Message object and set a small number of properties. You must
		'use cdoSendUsingPort (network connection) and not the SMTP server's pickup directory
		'(cdoSendUsingPickup).
		 
		Const cdoSendUsingPickup = 1
		Const cdoSendUsingPort = 2 'Must use this to use Delivery Notification
		Const cdoAnonymous = 0
		Const cdoBasic = 1 ' clear text
		Const cdoNTLM = 2 'NTLM
		'Delivery Status Notifications
		Const cdoDSNDefault = 0 'None
		Const cdoDSNNever = 1 'None
		Const cdoDSNFailure = 2 'Failure
		Const cdoDSNSuccess = 4 'Success
		Const cdoDSNDelay = 8 'Delay
		Const cdoDSNSuccessFailOrDelay = 14 'Success, failure or delay

		set objMsg = CreateObject("CDO.Message")
		set objConf = CreateObject("CDO.Configuration")

		Set objFlds = objConf.Fields
		With objFlds
		  '.Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = cdoSendUsingPort
		  '.Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = "mail.yourhost.com"
		  .Item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = cdoAnonymous
		  '.Item("http://schemas.microsoft.com/cdo/configuration/sendusername") = "your-username"
		  '.Item("http://schemas.microsoft.com/cdo/configuration/sendpassword") = "your-password"
		  .Update
		End With

		strBody = "This is a sample message." & vbCRLF
		strBody = strBody & "It was sent using CDO." & vbCRLF

		With objMsg
		  Set .Configuration = objConf
		  .To = emailTo
		  .From = emailFrom
		  .Subject = emailSubject
		  .TextBody = emailMessage
		   'use .HTMLBody to send HTML email.
		  '.Addattachment "c:\temp\Scripty.zip"
		  '.Fields("urn:schemas:mailheader:disposition-notification-to") = "me@my.com"
		  '.Fields("urn:schemas:mailheader:return-receipt-to") = "me@my.com"
		  '.DSNOptions = cdoDSNSuccessFailOrDelay
		  '.Fields.update
		  '.Send
		End With
	end function
	

function sendEmail4(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
smtpServer = "mail.ketadiablo.com"
set cdoMessage = Server.CreateObject("CDO.Message")
set cdoConfig = Server.CreateObject("CDO.Configuration")
cdoConfig.Fields("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
'cdoConfig.Fields("http://schemas.microsoft.com/cdo/configuration/smtpserver") = smtpServer
'This section provides the configuration information for the remote SMTP server.
cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpserver") ="smtp.gmail.com"
cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = 465 '587
cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = 1
cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpconnectiontimeout") = 60

' Google apps mail servers require outgoing authentication. Use a valid email address and password registered with Google Apps.
cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 0 'basic (clear-text) authentication
'cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1 'basic (clear-text) authentication
'cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/sendusername") ="info@thedomain.com" 'your Google apps mailbox address
'cdoConfig.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/sendpassword") ="password" 'Google apps password for that mailbox

cdoConfig.Fields.Update
set cdoMessage.Configuration = cdoConfig
cdoMessage.From = emailFrom
cdoMessage.To = emailTo
'if ccToAddr <> "" then
'cdoMessage.ReplyTo = Trim(ccToAddr)
'cdoMessage.CC = Trim(ccToAddr)
'elseif replyToAddr <> "" then
'cdoMessage.ReplyTo = Trim(replyToAddr)
'end if
cdoMessage.Subject = emailSubject
cdoMessage.TextBody = emailMessage
on error resume next
cdoMessage.Send
end function
	
	res=false 'jwdel
	res=sendEmail4("jw4results@gmail.com","johns.world@gmail.com","test email","this is a test",1) 'jwdel
	response.write "<p>email result=" & res 'jwdel
%>