<!--#include virtual='/ssi/dbconn.asp'-->
<%
ID = request.form("ID")
SQL = "SELECT userInfo.pdfToken FROM instruments.userInfo WHERE userInfo.ID=" & ID & " "
set rsDB = Server.CreateObject("ADODB.Recordset")

rsDB.Open SQL, instConn, 0,1

if not rsDB.BOF and not rsDB.EOF then ' no record found
	token = rsDB("pdfToken")
	checkToken = Left(token,7)
end if

if ( token = "" or isNull(token) or checkToken = "queued_" or checkToken = "error1_") then 'PDF not created yet
	response.write("0")
else
	response.write(token)
end if

rsDB.Close
set rsDB = nothing

%>