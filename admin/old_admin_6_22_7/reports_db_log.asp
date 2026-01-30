<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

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

	pageTitle = "Log Database Status:"
	basePageTitle = "<a href='reports.asp' class='linkHeading'>Reports:</a>&nbsp;"
	
	task = Request.Form("task")
	
	Set rsDB = server.CreateObject("ADODB.Recordset")

'	Group log info
	rsDB.Open "SELECT COUNT(logID) AS logTotalActive FROM info WHERE activeRecord=true;", logConn,1,1
	logTotalActive = rsDB("logTotalActive")
	rsDB.Close
	rsDB.Open "SELECT COUNT(logID) AS logasiAllowed FROM info WHERE asiAllowed=true AND activeRecord=true;", logConn,1,1
	logasiAllowed = rsDB("logasiAllowed")
	rsDB.Close
	rsDB.Open "SELECT COUNT(logID) AS logNoAccess FROM info WHERE asiAllowed=false AND activeRecord=true;", logConn,1,1
	logNoAccess = rsDB("logNoAccess")
	rsDB.Close
	
	rsDB.Open "SELECT COUNT(logID) AS logTotalInActive FROM info WHERE activeRecord=false;", logConn,1,1
	logTotalInActive = rsDB("logTotalInActive")
	rsDB.Close
	
'	Records in the info table
	rsDB.Open "SELECT COUNT(logID) AS infoTableCount FROM info WHERE logID > 0;", logConn,1,1
	infoTableCount = rsDB("infoTableCount")
	rsDB.Close
	
'	Records in history table
	rsDB.Open "SELECT COUNT(ID) AS historyTableCount FROM history WHERE ID > 0;", logConn,1,1
	historyTableCount = rsDB("historyTableCount")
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

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
    <td width="<%=tableWidth-50%>"><img src='../images/spacer.gif' width="<%=tableWidth-50%>" height='1'></td>
	<td width='50'><img src='../images/spacer.gif' width='50' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
	<td width='15'><img src='../images/spacer.gif' width='15' height='1'></td>
    <td width='<%=tableWidth-175%>'><img src='../images/spacer.gif' width='<%=tableWidth-175%>' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
	<td width='100'><img src='../images/spacer.gif' width='100' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr>
	<td height='18' colspan='<%=colSpan-4%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Group Log Entries</b>&nbsp;</td>
	<td class='headings' align='right'></td>
	<td class='headings' align='right'></td>
	<td class='headings' align='right'>Total</td>
	<td></td>
  </tr><!--
  <tr bgColor='#eeeeee'>
	<td height='20'>&nbsp;</td>
	<td>All <i>Active</i> Group Log Entries&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=addComma(logTotalActive)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>-->
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='5'></td>
  </tr>
  <tr>
	<td height='20'></td>
	<td>Open groups with inventory access allowed&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=addComma(logasiAllowed)%>&nbsp;</td>
	<td></td>
  </tr>
  <tr>
	<td height='20'></td>
	<td>Closed groups with no inventory access&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=addComma(logNoAccess)%>&nbsp;</td>
	<td></td>
  </tr>
<%
	logTotalActiveCheck = logasiAllowed+logNoAccess
	check1 = false
	if logTotalActive = logTotalActiveCheck then check1 = true
	check1Status = iconCheck
	if not check1 then check1Status = iconEx
%>
  <tr bgColor='#eeeeee'>
	<td height='20'>&nbsp;</td>
	<td>All <i>Active</i> Group Log Entries&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=showCheck(logTotalActiveCheck,check1)%>&nbsp;</td>
	<td><%=check1Status%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='20'></td>
  </tr>
  <tr>
	<td height='18' colspan='<%=colSpan-4%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<b>Log Database Summary</b>&nbsp;</td>
	<td class='headings' align='right'></td>
	<td class='headings' align='right'></td>
	<td class='headings' align='right'>Total</td>
	<td></td>
  </tr>
  <tr bgColor='#ffffff'>
	<td height='20'>&nbsp;</td>
	<td>All <i>Active</i> Group Log Entries&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=addComma(logTotalActive)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
  <tr bgColor='#ffffff'>
	<td height='20'>&nbsp;</td>
	<td>De-activated Group Log Entries&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=addComma(logTotalInActive)%>&nbsp;</td>
	<td>&nbsp;</td>
  </tr>
<%
	logTotalCheck = logTotalActive+logTotalInActive
	check2 = false
	if infoTableCount = logTotalCheck then check2 = true
	check2Status = iconCheck
	if not check2 then check2Status = iconEx
%>
  <tr bgColor='#eeeeee'>
	<td height='20'>&nbsp;</td>
	<td>All Group Log Entries&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=showCheck(logTotalCheck,check2)%>&nbsp;</td>
	<td><%=check2Status%></td>
  </tr>
<%
	checkInfo = false
	if logTotalCheck = infoTableCount then checkInfo = true
	checkInfoStatus = iconCheck
	if not checkInfo then checkInfoStatus = iconEx
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='20'></td>
  </tr>
  <tr><!--Database Tables Status-->
	<td height='18' colspan='<%=colSpan-4%>'><img src="../images/nav_dot.gif" WIDTH="10" HEIGHT="18">&nbsp;<b>Log Database Tables Status</b>&nbsp;</td>
	<td class='headings' align='right'></td>
	<td class='headings' align='right'></td>
	<td class='headings' align='right'>Total</td>
	<td></td>
  </tr>
  <tr bgColor='#ffffff'>
	<td height='20'>&nbsp;</td>
	<td>Info table record count&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=showCheck(infoTableCount,checkInfo)%>&nbsp;</td>
	<td><%=checkInfoStatus%></td>
  </tr>
<%
	Response.Write(addNote(checkInfo,"The Info table record count should match the All Group Log Entries total",colSpan))
	
	checkHistoryStatus = iconCheck
%>
  <tr bgColor='#eeeeee'>
	<td height='20'>&nbsp;</td>
	<td>History table record count&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'>&nbsp;</td>
	<td align='right'><%=showCheck(historyTableCount,true)%>&nbsp;</td>
	<td><%=checkHistoryStatus%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='20'></td>
  </tr>
  <tr><!--Group Code by Inventory Use-->
	<td height='18' colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<b>Group Code by Inventory Use</b>&nbsp;</td>
  </tr>
  <%
  
'	+++++	Verify group codes from all Inventories exist in the log
	missingGroupCount = 0
	totalMissingASICount = 0
	totalMissingOASICount = 0
	totalMissingASSETCount = 0
	missingGroupListHtml = ""
				
	allGroupsCount = 0	
'	Create an array for all group codes	being used by
'	actual 13R and 13O inventory records.
	Set cnDB = Server.CreateObject("ADODB.Connection")
	cnDB.Open instConn
	SQL = "SELECT DISTINCT contact.groupCode FROM contact WHERE groupCode > 0 AND (lblVersion='13R' OR lblVersion='13O') AND activeRecord=true ORDER BY groupCode ASC;"
	Set rstGetRows = cnDB.Execute(SQL)
	if not rstGetRows.bof and not rstGetRows.eof then
		groupCodes = rstGetRows.GetRows() ' make array (1,x) 0=groupCode
		rstGetRows.Close
		else
			dim groupCodes(1,1)
	end if
	Set rstGetRows = Nothing
	cnDB.Close
	Set cnDB = Nothing
	allGroupsCount = UBound(groupCodes, 2) + 1 ' add 1 to compensate for starting at 0		

	for c = 0 to allGroupsCount-1
		SQL = "SELECT info.logID FROM info WHERE groupCode=" & groupCodes(0,c)
		rsDB.Open SQL, logConn,0,1
		if rsDB.BOF and rsDB.EOF then ' no log entry found
			rsDB.close
			missingGroupCount = missingGroupCount + 1
			missingGroupListHtml = missingGroupListHtml & "<br>" & missingGroupCount & ")&nbsp;There is no group code " & groupCodes(0,c) & " log entry but <a href='groups_display.asp?groupCode=" & groupCodes(0,c) & "' class='linkMed'>group " & groupCodes(0,c) & " inventories</a> exist."

'			Get record count info for missing records
'			ASI inventory info
			rsDB.Open "SELECT COUNT(ID) AS missingASICount FROM contact WHERE lblVersion='13R' AND groupCode = " & groupCodes(0,c), instConn,1,1
			missingASICount = rsDB("missingASICount")
			totalMissingASICount = totalMissingASICount + missingASICount
			rsDB.Close
				
'			OASI inventory info		
			rsDB.Open "SELECT COUNT(ID) AS missingOASICount FROM contact WHERE lblVersion='13O' AND groupCode = " & groupCodes(0,c), instConn,1,1
			missingOASICount = rsDB("missingOASICount")
			totalMissingOASICount = totalMissingOASICount + missingOASICount
			rsDB.Close	
							
'			ASSET info
			rsDB.Open "SELECT COUNT(ID) AS missingASSETCount FROM contact WHERE groupCode = " & groupCodes(0,c), assetConn,1,1
			missingASSETCount = rsDB("missingASSETCount")
			totalMissingASSETCount = totalMissingASSETCount + missingASSETCount
	'		rsDB.Close

			missingGroupListHtml = missingGroupListHtml & "<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;ASI: " & missingASICount & " | OASI: " & missingOASICount & " | ASSET: " & missingASSETCount
		end if
		rsDB.close
	next

	checkMissing = false
	if missingGroupCount = 0 then checkMissing = true
	checkMissingStatus = iconCheck
	if not checkMissing then checkMissingStatus = iconEx
%>
  <tr bgColor='#eeeeee'>
	<td height='20'>&nbsp;</td>
	<td colspan='3'>Non-existent Group Codes that have Inventories assigned to them&nbsp;</td>
	<td align='right'><%=showCheck(missingGroupCount,checkMissing)%>&nbsp;</td>
	<td><%=checkMissingStatus%></td>
  </tr>
  <tr>
	<td></td>
	<td colspan='<%=colSpan-1%>'><%=missingGroupListHtml%></td>
  </tr>
  <tr>
	<td></td>
	<td colspan='<%=colSpan-1%>'>&nbsp;<br>Missing group code inventory totals:</td>
  </tr>
  <tr>
	<td></td>
	<td colspan='<%=colSpan-1%>'>ASI's:&nbsp;<%=addComma(totalMissingASICount)%></td>
  </tr>
  <tr>
	<td></td>
	<td colspan='<%=colSpan-1%>'>OASI's:&nbsp;<%=addComma(totalMissingOASICount)%></td>
  </tr>
  <tr>
	<td></td>
	<td colspan='<%=colSpan-1%>'>ASSET's:&nbsp;<%=addComma(totalMissingASSETCount)%></td>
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