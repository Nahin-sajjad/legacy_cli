<%
Response.Redirect("/index.asp")
Dim ObjSendMail
Set ObjSendMail = CreateObject("CDO.Message")
emailTo="jw4results@gmail.com"
emailSubject="sample email subject hg"
emailFrom="cli@connectiveleadership.com"
emailMessage="sample email message hg"
schema="http://schemas.microsoft.com/cdo/configuration/"

'This section provides the configuration information for the remote SMTPserver.

ObjSendMail.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2 'Send the message using the network (SMTP over the network).
ObjSendMail.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") ="pss21.win.hostgator.com"
ObjSendMail.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = 25
ObjSendMail.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = False 'Use SSL for the connection (True or False)
ObjSendMail.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpconnectiontimeout")= 60

ObjSendMail.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1 'basic (clear-text) authentication
ObjSendMail.Configuration.Fields.Item("http://schemas.microsoft.com/cdo/configuration/sendusername") = "connecti@connectiveleadership.com" '"sendmail@connectiveleadership.com"
ObjSendMail.Configuration.Fields.Item ("http://schemas.microsoft.com/cdo/configuration/sendpassword") = "7jjgDB7QKyo0wC4T" '"s#nDm@1L!"

ObjSendMail.Configuration.Fields.Update

'End remote SMTP server configuration section==

ObjSendMail.To = emailTo
ObjSendMail.Subject = emailSubject
ObjSendMail.From = emailFrom
ObjSendMail.TextBody = emailMessage
ObjSendMail.Send

Set ObjSendMail = Nothing
%>
<p>HG email sent