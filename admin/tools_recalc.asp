<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = false
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
'	passAccess check disabled to allow for monthly scheduled task
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
'	+++++	Define page vars
	frameName = "tools_recalc"
	tableWidth = 600
	colSpan = 2

	pageTitle = "Recalculate group log counts"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	msgText = ""
	
	viewGroupHtml = ""
	editGroupHtml = ""
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
	function recalcLog(subURL) {
		if (confirm("You are about to recalculate the entire group log and this can take some time. Do you wish to proceed?")) {
			location.href = subURL;
			}
		}// recalcLog()
//-->
</script>

<link rel='stylesheet' href='../styles.css' type='text/css'>

<style>
	.editFormTextFormatShort { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 60px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body onLoad="document.editForm.groupCode.focus();" background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<form method="post" action="<%=frameName%>.asp" name="editForm" id='editForm'>
 
<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading2">
    <td width="<%=tableWidth-250%>"><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height='1'></td>
	<td width='250'><img src='../images/spacer.gif' width='250' height='1'></td>
  </tr>
  <tr class="heading1">
    <td align="left" height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class="heading2">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="250" height="1"></td>
  </tr>
<%
	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDB2 = Server.CreateObject("ADODB.Recordset")
	
	if Request.QueryString("task") = "all" then
		msgText = "The ASI, OASI and ASSET record count totals for the entire group log have been re-calculated <font color='#009900'>successfully</font>."
		msgText = msgText & "<br>&nbsp;<br><small>(Record count totals are displayed as new value/original value)</small>"
		call displayMsg(msgText) ' ssi/functions_extras
		server.ScriptTimeout = 60 * 15 ' 15 minutes
		
		'add nonbinary 01172020
		rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.asi360Count, infoInfo.asi360CountM, infoInfo.asi360CountF, infoInfo.asi360CountU, infoInfo.aspAsi360Count, infoInfo.aspAsi360CountM, infoInfo.aspAsi360CountF, infoInfo.aspAsi360CountU FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE groupCode > 0 ORDER BY groupCode", logConn,1,3
		while not rsDB.EOF
			groupCode = rsDB("groupCode")
			call setCount(groupCode,true) ' ../ssi/asi_record_display.asp
			rsDB.MoveNext
		wend
		rsDB.close
		server.ScriptTimeout = 90 ' seconds - reset to default
		call hr() ' functions_record_display 
		call lineFeed(10) ' functions_record_display
	end if ' all
	
	if Request.QueryString("groupCode") <> "" or Request.Form("groupCode") <> "" then
		groupCode = Request.Form("groupCode")
		if groupCode = "" then groupCode = Request.QueryString("groupCode")
		
		if isNumeric(groupCode) and groupCode <> "" then
			viewGroupHtml = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_log_display.gif' border='0' width='18' height='18'>&nbsp;View Group " & groupCode & " Details</a>"
			editGroupHtml = "<a href='log_edit.asp?gc=" & groupCode & "' class='linkMed'><img src='../images/system/icon_system_log_edit.gif' alt='Edit group log' width='18' height='18' border='0'>&nbsp;Edit the Group " & groupCode & " Log Entry</a>"
	
			'add nonbinary 01172020
			rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.asi360Count, infoInfo.asi360CountM, infoInfo.asi360CountF, infoInfo.asi360CountU, infoInfo.aspAsi360Count, infoInfo.aspAsi360CountM, infoInfo.aspAsi360CountF, infoInfo.aspAsi360CountU FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode, logConn,1,3
			if not rsDB.EOF then
				msgText = "The ASI, OASI and ASSET record count totals in the group log for group " & groupCode & " have been re-calculated <font color='#009900'>successfully</font>."
				msgText = msgText & "<br>&nbsp;<br><small>(Record count totals are displayed as new value/original value)</small>"
				call displayMsg(msgText) ' ssi/functions_extras
				call setCount(groupCode,true) ' ../ssi/asi_record_display.asp
				
				Response.Write("<tr><td colspan='" & colspan & "'>" & editGroupHtml & "<br>" &  viewGroupHtml & "<br>&nbsp;</td></tr>" & chr(10))
				
			end if
			rsDB.Close
			else ' not a valid group code
				call displayMsg("Please enter a valid group code") ' ssi/functions_extras
		end if
		call hr() ' functions_record_display
		call lineFeed(10) ' functions_record_display
	end if ' single
	
	Set rsDB = Nothing
	Set rsDB2 = Nothing

%>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;Recalculate a single group:&nbsp;<input type="text" class='editFormTextFormatShort' name="groupCode" value='<%=groupCode%>' size="10">&nbsp;&nbsp;<img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href='javascript:document.editForm.submit();' class='linkMed'>Recalculate this single group</a></td>
  </tr>
  
  </form>
  
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;<br><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<a href="javascript:recalcLog('<%=frameName%>.asp?task=all');" class="linkMed">Recalculate the entire group log</a><br>&nbsp;&nbsp;&nbsp;<small>(This can take ten minutes, please be patient and do not leave this page.)</small><br>&nbsp;<br></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
