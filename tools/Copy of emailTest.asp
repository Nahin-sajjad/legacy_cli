<%
emailTo="jw4results@gmail.com"
emailSubject="sample email subject"
emailFrom="johns.world@gmail.com"
emailMessage="sample email message"
schema=""http://schemas.microsoft.com/cdo/configuration/"
'Set cdoConfig=CreateObject("CDO.Configuration")
'cdoConfig.Fields.Item(cdoSendUsingMethod)=25
'cdoConfig.Fields.Item(cdoSMTPServer)="mail.migrate.connectiveleadership.com"
'cdoConfig.Fields.Update
Set cdoMessage=CreateObject("CDO.Message")
'cdoMessage.Set.Configuration=cdoConfig
cdoMessage.Subject=emailSubject
cdoMessage.From=emailFrom
cdoMessage.To=emailTo
'cdoMessage.Bcc=emailTo
'cdoMessage.Bcc=application("adminEmail")
'cdoMessage.Cc=emailTo
cdoMessage.TextBody=emailMessage
'cdoMessage.HTMLBody=emailMessage
'cdoMessage.AddAttachment=subImageArray(c,0)
SMTP Network
cdoMessage.Configuration.Fields.Item (schema & "sendusing")=2
Name or IP of remote SMTP server
cdoMessage.Configuration.Fields.Item (schema & "smtpserver")="mail.migrate.connectiveleadership.com"
Server port
cdoMessage.Configuration.Fields.Item (schema & "smtpserverport")=25 
Authentication
cdoMessage.Configuration.Fields.Item (schema & "smtpauthenticate")=1
???
cdoMessage.Configuration.Fields.Item (schema & "smtpusessl")=1
SMTP Timeout
cdoMessage.Configuration.Fields.Item (schema & "smtpconnectiontimeout")=60
User name
cdoMessage.Configuration.Fields.Item (schema & "sendusername")="cli@migrate.connectiveleadership.com" 
User password
cdoMessage.Configuration.Fields.Item (schema & "sendpassword")="2?Pctf04" 
cdoMessage.Configuration.Fields.Update
cdoMessage.Send
set cdoMessage=nothing
'set cdoConfig=nothing
response.write "Email Sent"
%>