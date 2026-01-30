<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

	
<%
'	+++++	Define page vars
	pageSingle = "System Emails"
	pageMultiple = "System Emails"
	frameName = "email"

	pageTitle = "System Emails"
	basePageTitle = "System Emails"
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")

	emailIdQuery = request.QueryString("emailID")
	
	rsDB.Open "SELECT * FROM emails.messages WHERE ID = '"& emailIdQuery & "'", emailConn , 1, 3
	if not rsDB.EOF then
			response.Write(rsDB("message"))
	end if
	rsDB.Close
						
	set rsDB = Nothing
	
%>
