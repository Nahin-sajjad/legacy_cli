<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "customer"
	frameName = "account"
	extraWidth = 22
	tableWidth = 792 - extraWidth
	colSpan = 3
	
	pageTitle = "Account Profile"
		
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")
	
	eCode = Request.QueryString("eCode")
	ID = session("memberID")
	
	Set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if ID > 0 then ' existing record
		if eCode = "" then ' no validation error - first time to page - set fields from db
'			+++++	Begin account variable retreival: 9/21/5
			SQL = "SELECT account.*, accountInfo.* FROM (records.account LEFT JOIN records.accountInfo ON account.ID=accountInfo.ID) WHERE account.ID=" & ID
'			Response.Write("<br>SQL=" & SQL )
			rsDB.Open SQL, recordsConn, 0,1
			if rsDB.BOF and rsDB.EOF then ' no account found
				rsDB.Close
				set rsDB = Nothing
				Response.Redirect( "account_edit1.asp?msgText=&search=hold")
			end if

			newPassword = Request.form("newPassword")
			if testPasswordStrength(newPassword) then
				response.Write(session("accountID"))
'				response.End()
				call updatePassword(newPassword)
				Response.Redirect( "account.asp?msgCode=14")
				else
				Response.Redirect( "passwordChange.asp?msgCode=1")			
			end if
			rsDB.close

		end if ' if eCode = ""	
	end if ' ID > 0
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
</head>
<body>
</body>
</html>
