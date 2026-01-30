<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/asi_record_display.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "Log Entry"
	pageMultiple = "Log Entries"
	frameName = "log"
	tableWidth = 600
	colspan = 2
	
	lowGroup = 1 ' getGroupRange() global vars
	highGroup = 9998
	show9999 = true
	showUnused = true
	call getGroupRange() ' ../ssi/asi_record_display.asp
	
	pageTitle = "Groups " & lowGroup & " Through " & highGroup
	basePageTitle = "<a href='../kb/menu_log.asp' class='linkHeading'>Group Log:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?logID=0' class='linkMed' target='main'><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'>&nbsp;Add a new " & pageSingle & "</a>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 40px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='<%=tableWidth-100%>' colspan='<%=colSpan-1%>'><img src='../images/spacer.gif' width='<%=tableWidth-100%>' height='1'></td>
	<td width='100'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td colspan='<%=colSpan-1%>' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='fontMed' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>

<form method='post' name='recordInfo' id='recordInfo' action='../admin/log.asp' target='main'>
<input type='hidden' name='task' value='newRange'>
  <tr>
	<td colspan="<%=colSpan%>"><%=pageInfoNewHtml%>&nbsp;&nbsp;&nbsp;&nbsp;Display groups <input class='editFormTextFormatShort' type='text' size='6' name='lowGroup' value='<%=lowGroup%>'> to <input class='editFormTextFormatShort' type='text' size='6' name='highGroup' value='<%=highGroup%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.recordInfo.submit();' class='linkMed'>Display This Range</a></td>
  </tr>
</form>

  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/spacer.gif' width="10" height='10'></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr>
	<td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
<%
	tableWidth = 680
	colspan = 12
	
	call setUpLogTable(tableWidth,colSpan) ' ../ssi/asi_record_display.asp
	call setUpLogHeadings(tableWidth,colSpan,"log_display_content","logContent")' ../ssi/asi_record_display.asp
%>

</table>
</center></div>

<p>&nbsp;</p>

</body>
</html>