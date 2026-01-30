<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	
'	function in this page:
'	addNote()
'	addComma()
'	showCheck()
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<%
'	+++++	Define page vars
	frameName = "reports"
	tableWidth = 600
	colSpan = 6

	pageTitle = "Records Database Status"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	
	task = Request.Form("task")
	
	Set rsDB = server.CreateObject("ADODB.Recordset")

'	Admin info
'	rsDB.Open "SELECT COUNT(ID) AS adminTotalCount FROM users WHERE ID > 0;", adminConn,1,1
'	adminTotalCount = rsDB("adminTotalCount")
'	rsDB.Close
'	rsDB.Open "SELECT COUNT(ID) AS adminTotalActive FROM users WHERE activeRecord=true;", adminConn,1,1
'	adminTotalActive = rsDB("adminTotalActive")
'	rsDB.Close
'	rsDB.Open "SELECT COUNT(ID) AS adminTotalInActive FROM users WHERE activeRecord=false;", adminConn,1,1
'	adminTotalInActive = rsDB("adminTotalInActive")
'	rsDB.Close
	
'	Records in documents table
	rsDB.CursorLocation = 3
	rsDB.Open "SELECT COUNT(ID) AS documentsTableCount FROM records.documents WHERE ID > 0;", recordsConn,0,1
	documentsTableCount = rsDB("documentsTableCount")
	rsDB.Close
	
'	+++++	common html blocks
	function getServerImageUrl() ' temp
		getServerImageUrl="../"
	end function
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.headings {	color: #006699;
	background-color: ffffff;
	text-decoration: underline;
	font-size: 12px;
	font-family: Arial, Helvetica;
	font-weight: bold; }
</style>
</head>

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
    <td width="<%=tableWidth-50%>"><img src="../images/spacer.gif" width="<%=tableWidth-50%>" height="1"></td>
	<td width="50"><img src="../images/spacer.gif" width="50" height="1"></td>
  </tr>
  <tr class="heading1">
    <td height="26"><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td width="15"><img src="../images/spacer.gif" width="15" height="1"></td>
    <td width="<%=tableWidth-175%>"><img src="../images/spacer.gif" width="<%=tableWidth-175%>" height="1"></td>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
	<td width="100"><img src="../images/spacer.gif" width="100" height="1"></td>
	<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
  </tr><!--
  <tr>
	<td height="18" colspan="<%=colSpan-4%>"><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Administrators</b>&nbsp;</td>
	<td class="headings" align="right"></td>
	<td class="headings" align="right"></td>
	<td class="headings" align="right">Total</td>
	<td></td>
  </tr>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>All Administrator Accounts&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(adminTotalCount)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>-->
  <!--
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="5"></td>
  </tr>-->
  <!--
  <tr>
	<td height="20"></td>
	<td><i>Active</i> Administrator Accounts&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(adminTotalActive)%>&nbsp;</td>
  </tr>
  <tr>
	<td height="20"></td>
	<td>De-Activated Administrator Accounts&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=addComma(adminTotalInActive)%>&nbsp;</td>
	<td></td>
  </tr>
<%
	adminTotalActiveCheck = adminTotalActive+adminTotalInActive
	check1 = false
	if adminTotalCount = adminTotalActiveCheck then check1 = true
	check1Status = iconCheck
	if not check1 then check1Status = iconEx
%>
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>All Administrator Accounts&nbsp;(Double check)</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=showCheck(adminTotalActiveCheck,check1)%>&nbsp;</td>
	<td><%=check1Status%></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
  <tr>
	<td height="18" colspan="<%=colSpan%>"><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<b>Active Administrator Accounts (<%=adminTotalActive%>)</b>&nbsp;</td>
  </tr>
<%
	SQL = "SELECT users.ID, users.groupCode, users.firstName, users.lastName FROM users WHERE activeRecord=true ORDER BY firstName"
	rsDB.CursorLocation = 3
	rsDB.Open SQL, adminConn,0,1
	if not rsDB.BOF and not rsDB.EOF then ' records found
		while not rsDB.eof
			ID = rsDB("ID")
			
			fullName = rsDB("firstName") & " " & rsDB("lastName")
			if fullName = " " then fullName = "No name on file"
			
			groupCodeInfo = " | Linked to group " & rsDB("groupCode")
			if rsDB("groupCode") = "" or isNull(rsDB("groupCode")) then groupCodeInfo = ""
			
			Response.Write("<tr><td height='20'></td>" & chr(10))
			Response.Write("<td colspan='" & colspan & "'>ID# " & rsDB("ID") & " " & fullName & groupCodeInfo & "</td></tr>" & chr(10))
			rsDB.MoveNext
		wend
	end if
	rsDB.close

	check2 = false
	if usersTableCount = adminTotalActive+adminTotalInActive then check2 = true
	checkUsersStatus = iconCheck
	if not check2 then checkUsersStatus = iconEx
%>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>-->
  <tr bgColor="#eeeeee">
	<td height="20">&nbsp;</td>
	<td>Documents table record count&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right">&nbsp;</td>
	<td align="right"><%=showCheck(documentsTableCount,true)%>&nbsp;</td>
	<td><img src="../images/system/icon_check.gif" width='18' height='18'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><img src="../images/spacer.gif" width="10" height="20"></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>

<%
	function addNote(subTrueFalse,subText,subColSpan)
		addNote = ""
		if not subTrueFalse then ' add highlited text
			addNote = "<tr><td></td>" & chr (10)
			addNote = addNote & "<td colspan='" & subColSpan-1 & "' class='fontSmall'><font color='#990000'>&nbsp;&nbsp;("
			addNote = addNote & subText
			addNote = addNote & ")</font></td></tr>" & chr(10)
		end if
	end function

	function addComma(subValue)
		if isNumeric(subValue) then
			if subValue = "" then subValue = 0
			addComma = formatNumber(subValue,0,-1,-1)
			else
				addComma = "N/A"
		end if
	end function
	
	function showCheck(subValue,subOK)
		if isNumeric(subValue) then
			showCheck = formatNumber(subValue,0,0,-1)
			if subValue = 0 then showCheck = 0
			else
				showCheck = "N/A"
		end if
		if subOK then ' green
			showCheck = "<font color='#009900'>" & showCheck & "</font>"
			else ' red - not validated
				showCheck = "<font color='#990000'>" & showCheck & "</font>"
		end if
	end function
	
	set rsDB = nothing
%>
