<%
Response.Redirect("/index.asp")
emailTo="jw4results@gmail.com"
emailTo="cli@connectiveleadership.com" 'error '8004020f'
emailSubject="sample email subject for test new prod site"
emailFrom="cli@connectiveleadership.com"
emailMessage="sample email message for testing new prod site"
schema="http://schemas.microsoft.com/cdo/configuration/"

Set cdoMessage=CreateObject("CDO.Message")
cdoMessage.Subject=emailSubject
cdoMessage.From=emailFrom
cdoMessage.To=emailTo
cdoMessage.TextBody=emailMessage
'SMTP Network
cdoMessage.Configuration.Fields.Item (schema & "sendusing") = 2
'Name or IP of remote SMTP server
cdoMessage.Configuration.Fields.Item (schema & "smtpserver") = "pss21.win.hostgator.com"
'Server port
cdoMessage.Configuration.Fields.Item (schema & "smtpserverport") = 25
'Authentication
cdoMessage.Configuration.Fields.Item (schema & "smtpauthenticate") = 1
'SSL Email
cdoMessage.Configuration.Fields.Item (schema & "smtpusessl") = False
'SMTP Timeout
cdoMessage.Configuration.Fields.Item (schema & "smtpconnectiontimeout") = 60
'User Name
cdoMessage.Configuration.Fields.Item (schema & "sendusername") = "connecti@connectiveleadership.com"
'User Password
cdoMessage.Configuration.Fields.Item (schema & "sendpassword") = "7jjgDB7QKyo0wC4T"
'Update Configuration
cdoMessage.Configuration.Fields.Update
cdoMessage.Send
set cdoMessage=nothing
response.write "<br>Email Sent"
%>