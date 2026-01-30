<%
Response.Buffer=true
%>
	<!--#include virtual='/ssi/dbconn.asp'-->
	<!--#include virtual='/ssi/functions_formatting.asp'-->
	<!--#include virtual='/ssi/functions_record_display.asp'-->
	<!--#include virtual='/ssi/display_style_scores.asp'-->
	<!--#include virtual='/ssi/functions_extras.asp'-->
	<!--#include virtual='/ssi/asi_record_display.asp'-->

<%
Session.CodePage = 65001
'session("passAccess") = true 'gives script admin level access on generateHTML3.asp so it doesn't logout

currentJob = Request.QueryString("currentJob")
batchTotal = Request.QueryString("batchTotal")
token = Request.QueryString("token")

set rsDB = Server.CreateObject("ADODB.RecordSet")

if currentJob = "begin" then 'start of web job, let's get ready to process the first record
	currentJob = 0
	batchTotal = 10 ' arbitrary value for number of records to process per web job

Else 'a PDF was just generated, we must store the token into pdfToken column
	' Update the pdfToken
	ID = Request.QueryString("ID")
	SQL = "SELECT userinfo.pdfToken, userinfo.ID FROM instruments.userinfo WHERE userinfo.ID = '" & ID & "'"
	rsDB.Open SQL, instConn, 1, 3
	rsDB("pdfToken") = token
	rsDB.Update
	rsDB.Close

end if

response.write("currentJob: " & currentJob)
response.write("<br>batchTotal: " & batchTotal)
'currentJob = cInt(currentJob)
'batchTotal = cInt(batchTotal)

if currentJob <= batchTotal then
	selectSQL = "SELECT TOP 1 contact.lblVersion, contact.ID, contact.activeRecord, contact.personalPrivacy, contact.lastName, userinfo.pdfToken "
	fromSQL = "FROM instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID "
	whereSQL = "WHERE ( "
	whereSQL = whereSQL & "contact.lblVersion = '13R' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13O' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13AR' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13EM' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13EF' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13AEM' OR "
	whereSQL = whereSQL & "contact.lblVersion = '13AEF' ) AND "
	whereSQL = whereSQL & "contact.personalPrivacy <> 1 AND "
	whereSQL = whereSQL & "contact.activeRecord=1 AND "
	whereSQL = whereSQL & "contact.lastName != '' AND "
	whereSQL = whereSQL & "contact.lastName IS NOT NULL AND "
	whereSQL = whereSQL & "contact.lastName NOT LIKE '%#%' AND "
	whereSQL = whereSQL & "contact.dateUpdated != '' AND "
	whereSQL = whereSQL & "contact.lblTime != '' AND "
	'whereSQL = whereSQL & "contact.dateUpdated > '5/1/2017' AND "
	whereSQL = whereSQL & "userinfo.pdfToken IS NULL "
	SQL = selectSQL & fromSQL & whereSQL

	rsDB.Open SQL, instConn, 0,1
		while not rsDB.eof
			ID = rsDB("ID")
			lastName = rsDB("lastName")
			token = generateRandomString(32, 32)
			rsDB.MoveNext
		wend
	rsDB.Close

	destinationURL = "https://assess.connectiveleadership.com/instruments/generateHTML3.asp?"
	destinationURL = destinationURL &  "lastName=" & lastName & "&"
	destinationURL = destinationURL &  "ID=" & ID & "&"
	destinationURL = destinationURL &  "token=" & token & "&"
	destinationURL = destinationURL &  "currentJob=" & currentJob & "&"
	destinationURL = destinationURL &  "batchTotal=" & batchTotal & "&"
	destinationURL = destinationURL &  "pdfJob=batch"

	response.write("currentJob: " & currentJob & "<br>")	
	response.write("batchTotal: " & currentJob & "<br>")	
	response.write("destinationURL: " & destinationURL)	
	'response.end

else 
destinationURL = "done"
response.end

end if

%>
<!DOCTYPE html>
<html>
<head>
	<meta charset="UTF-8">
	<title></title>
</head>
<body>
<%=destinationURL%>

<%
if not ( destinationURL = "done" ) then
	Response.Redirect(destinationURL)
	Response.Flush
end if
%>
</body>
</html>