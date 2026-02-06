<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"
	if not session("passAccess") then Response.Redirect("../login.asp?task=logout")
	
	isError = false
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%	
'	+++++	Define page vars
	pageSingle = "upgrade history entry"
	frameName = "history"
	tableWidth = 600
	colSpan = 3
	
	pageTitle = "Upgrade History"
	basePageTitle = "<a href='menu_kb.asp' class='linkHeading'>Knowledge Base:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	ID = Request.QueryString("ID")
	if ID = "" or not isNumeric(ID) then isError = true

	function prepBody( memoField )
'		if not isNull(memoField) then
			memoField = replace(memoField,chr(10),"<br>")
			memoField = replace(memoField,chr(10) & chr(13),"<br>&nbsp;<br>")
'		end if
		prepBody = memoField
	end function

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

</head>

<body leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_popup.asp'-->

<div align="center"><center>
<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
    <td width="30"><img src="../images/spacer.gif" width="30" height="1"></td>
	<td width="<%=tableWidth-100%>"><img src="../images/spacer.gif" width="<%=tableWidth-100%>" height="1"></td>
    <td width="70"><img src="../images/spacer.gif" width="70" height="1"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>" align="left" valign="bottom"><font class="fontHeading">Knowledge base: Upgrade history</font>&nbsp;<font><b>Entry #<%=ID%>&nbsp;</b></font><br><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;<br></td>
  </tr>
<%		

if not isError then
	SQL = "SELECT history.* FROM log.history WHERE ID = " & ID
	rsDB.Open SQL, logConn,0,1
	if not rsDB.BOF and not rsDB.EOF then
		dateAdded = rsDB("dateAdded")
		author = rsDB("author")
		title = rsDB("title")
		
		body = prepBody(rsDB("body"))
'		footer = prepBody(rsDB("footer"))
				
		Response.Write("<tr><td colspan='" & colSpan-1 & "'><font class='fontHeading'>" & title & "</font><br>by " & author & "</td>" & chr(10))
		Response.Write("<td align='right'>" & dateAdded & "</td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10))
				
		Response.Write("<tr><td></td><td align='left' colspan='" & colSpan-1 & "'>" & body & "</td></tr>" & chr(10))
		Response.Write("<tr><td colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10))
		
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'><a href='" & frameName & "_display.asp?ID=" & ID-1 & "' class='linkMed'><img src='../images/system/icon_arrow_left.gif' border='0'>Previous entry</a>&nbsp;<img src='../images/spacer.gif' width='40' height='10'>&nbsp;<a href='" & frameName & "_display.asp?ID=" & ID+1 & "' class='linkMed'>Next entry<img src='../images/system/icon_arrow_right.gif' border='0'></a></td></tr>")
		
		else
			isError = true
	end if ' not rsDB.BOF and not rsDB.EOF
	rsDB.Close

end if ' isError

set rsDB = Nothing

%>
  <tr>
	<td colspan="<%=colSpan%>" align="center">&nbsp;<br><img src="../images/system/icon_close.gif" width="18" height="18">&nbsp;<a href="javascript:window.close();" class="linkMed">Close This Window</a>&nbsp;<img src="../images/system/icon_close.gif" width="18" height="18"></td>
  <tr>
</table>
</center></div>

<p>&nbsp;</p>
			
</body>
</html>


