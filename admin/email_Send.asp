<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->
<%

emailID = Request.form("emailID")
emailTo = Request.form("emailTo")
attachmentAgeOK = Request.form("attachmentAgeOK")

set rsDB = Server.CreateObject("ADODB.RecordSet")
rsDB.Open "SELECT * FROM emails.messages WHERE ID = '"& emailID & "'", emailConn , 0, 3
if not rsDB.EOF then
	emailFrom = rsDB("from")
	emailFromName = rsDB("fromName")
	emailSubject = rsDB("subject")
	emailMessage = rsDB("message")
	emailAttachment = rsDB("attachment")
end if
rsDB.Close
					
set rsDB = Nothing


if (attachmentAgeOK = "Yes") then
	Call sendEmailAttach(emailTo,emailFrom,emailSubject,emailMessage,"1",emailAttachment)
Else
	Call sendEmail(emailTo,emailFrom,emailSubject,emailMessage,"1")
end if


%>