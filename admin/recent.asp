<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	if not session("adminAccess") then Response.Redirect("groups_display.asp?groupCode=" & session("groupCode"))
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/asi_record_display.asp'-->

<%
'	+++++	Define page vars
	frameName = "recent"
	tableWidth = 600
	colSpan = 8
	listCount = 10
	
	pageTitle = "Recent Group Activity"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageIcon2Html = "<img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<script language="javascript">
<!--
	function deleteBadRecord() {
		if (confirm("This will remove this record from the database and this action is permanent. Do you want to proceed?")) {
			document.deleteRecord.submit();
			}
		}// deleteBadRecord()
// -->
</script>

</head>

<body leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr>
	<td width="<%=tableWidth-80%>"><img src="../images/spacer.gif" width="<%=tableWidth-80%>" height="1"></td>
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class='tableStyle2aDiv' align="left" height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align="right" valign="bottom"><%=pageIconHtml%><%=pageIcon2Html%></td>
  </tr>
</table>
</center></div>

<%
	if session("adminAccess") then
%>
		<img src="../images/spacer.gif" width="10" height="10"><br>

		<div align="center"><center>
		<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
		  <tr><!--	Groups	-->
			<td colspan="<%=colSpan-1%>" height='22'><a href='log.asp?sortBy=dateUpdated' class='linkHeading'>Recently Updated Groups</a>&nbsp;(Top ten)</td>
			<td align='right'><img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'></td>
		  </tr>
		  <tr>
			<td colspan="<%=colSpan%>"><img src="../images/spacer_h1.gif" width="<%=tableWidth%>" height="2"></td>
		  </tr>
		  <tr>
			<td width="35"><img src="../images/spacer.gif" width="35" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="60"><img src="../images/spacer.gif" width="60" height="1"></td>
			<td width="<%=tableWidth-195%>"><img src="../images/spacer.gif" width="<%=tableWidth-195%>" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		  </tr>
<%
		function getGroupCounts(subAsi,subOasi,subAsset,subAspAsi,subAspOasi,sub360,subAsiUsers,subOasiUsers,subAssetUsers,subAspAsiUsers,subAspOasiUsers,subAsi360Users,subAspAsi360Users,subAsp360)
					
			if isNumeric(subAsi) and not isNull(subAsi) and subAsi > 0 then subAsi = "<font color='#" & application("graphColorAsiM") & "'>" & subAsi & "</font>" else subAsi = "0"
			if isNumeric(subOasi) and not isNull(subOasi) and subOasi > 0 then subOasi = "<font color='#" & application("graphColorOasiM") & "'>" & subOasi & "</font>" else subOasi = "0"
			if isNumeric(subAsset) and not isNull(subAsset) and subAsset > 0 then subAsset = "<font color='#" & application("graphColorAsset") & "'>" & subAsset & "</font>" else subAsset = "0"
			if isNumeric(subAspAsi) and not isNull(subAspAsi) and subAspAsi > 0 then subAspAsi = "<font color='#" & application("graphColorAsiM") & "'>" & subAspAsi & "</font>" else subAspAsi = "0"
			if isNumeric(subAspOasi) and not isNull(subAspOasi) and subAspOasi > 0 then subAspOasi = "<font color='#" & application("graphColorOasiM") & "'>" & subAspOasi & "</font>" else subAspOasi = "0"
			if sub360 > -1 then sub360html = "<font color='#" & application("graphColor360") & "'>" & sub360 & "</font>" else sub360html = "0"
			if subAsp360 > -1 then subAsp360html = "<font color='#" & application("graphColor360") & "'>" & subAsp360 & "</font>" else subAsp360html = "0"
				
			if isNumeric(subAsiUsers) and not isNull(subAsiUsers) and subAsiUsers > 0 then subAsiUsers = "<font color='#" & application("graphColorAsiM") & "'>" & subAsiUsers & "</font>" else subAsiUsers = "0"
			if isNumeric(subOasiUsers) and not isNull(subOasiUsers) and subOasiUsers > 0 then subOasiUsers = "<font color='#" & application("graphColorOasiM") & "'>" & subOasiUsers & "</font>" else subOasiUsers = "0"
			if isNumeric(subAspAsiUsers) and not isNull(subAspAsiUsers) and subAspAsiUsers > 0 then subAspAsiUsers = "<font color='#" & application("graphColorAsiM") & "'>" & subAspAsiUsers & "</font>" else subAspAsiUsers = "0"
			if isNumeric(subAspOasiUsers) and not isNull(subAspOasiUsers) and subAspOasiUsers > 0 then subAspOasiUsers = "<font color='#" & application("graphColorOasiM") & "'>" & subAspOasiUsers & "</font>" else subAspOasiUsers = "0"
			if isNumeric(subAssetUsers) and not isNull(subAssetUsers) and subAssetUsers > 0 then subAssetUsers = "<font color='#" & application("graphColorAsset") & "'>" & subAssetUsers & "</font>" else subAssetUsers = "0"
			if sub360 > -1 and isNumeric(subAsi360Users) and not isNull(subAsi360Users) and subAsi360Users > 0 then subAsi360Users = "<font color='#" & application("graphColor360") & "'>" & subAsi360Users & "</font>" else subAsi360Users = "0"
			if subAsp360 > -1 and isNumeric(subAspAsi360Users) and not isNull(subAspAsi360Users) and subAspAsi360Users > 0 then subAspAsi360Users = "<font color='#" & application("graphColor360") & "'>" & subAspAsi360Users & "</font>" else subAspAsi360Users = "0"
			
			spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
			spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
			getGroupCounts = "</b>Actual participants:</b>&nbsp;&nbsp;ASI:" & subAsi & " | OASI:" & subOasi & " | A-ASI:" & subAspAsi & " | A-OASI:" & subAspOasi & " | ASSET:" & subAsset
			if sub360 > -1 then getGroupCounts = getGroupCounts & "<br /><b>" & spcs & "</b>360 Eval:" & sub360html
			if sub360 <= -1 and subAsp360 > -1 then getGroupCounts = getGroupCounts & "<br /><b>" & spcs & "</b>"
			if sub360 > -1 and subAsp360 > -1 then getGroupCounts = getGroupCounts & " | "
			if subAsp360 > -1 then getGroupCounts = getGroupCounts & "A-360 Eval:" & subAsp360html
			getGroupCounts = getGroupCounts & "<br></b>Expected participants:</b>&nbsp;&nbsp;ASI:" & subAsiUsers & " | OASI:" & subOasiUsers & " | A-ASI:" & subAspAsiUsers & " | A-OASI:" & subAspOasiUsers & " | ASSET:" & subAssetUsers
			if sub360 > -1 then getGroupCounts = getGroupCounts & "<br /><b>" & spcs & "</b>360 Eval:" & subAsi360Users
			if sub360 <= -1 and subAsp360 > -1 then getGroupCounts = getGroupCounts & "<br /><b>" & spcs & "</b>"
			if sub360 > -1 and subAsp360 > -1 then getGroupCounts = getGroupCounts & " | "
			if subAsp360 > -1 then getGroupCounts = getGroupCounts & "A-360 Eval:" & subAspAsi360Users
		end function
				
		itemCount = 0
		SQL = "SELECT DISTINCT TOP 11 info.groupCode, info.ID, info.activeRecord, info.dateAdded, info.dateUpdated, info.groupName, info.groupTypeID, info.asiAllowed, info.oasiAllowed, info.assetAllowed, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.aspAsiUsers, infoInfo.aspOasiUsers, infoInfo.assetUsers, infoInfo.asi360Users, infoInfo.aspAsi360Users FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE groupCode <> 0 ORDER BY dateUpdated DESC" '  AND activeRecord=true 
		rsDB.Open SQL, logConn, 1,3
		if not rsDB.EOF AND not rsDB.BOF then
			rowFormat = "tableFont"
			do while not rsDB.EOF
				groupCode = rsDB("groupCode")
				groupCodeLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='tableLinkColored'><b>" & groupCode & "</b></a>"
			'	displayGroupIcon = "<a href='groups_display.asp?groupCode=" & groupCode & "'><img src='../images/system/icon_system_log_display.gif' border='0'></a>"
				editGroupIcon = "<a href='log_edit.asp?gc=" & groupCode & "'><img src='../images/system/icon_system_log_edit.gif' alt='Edit group log' border='0'></a>"
				groupSummaryIcon = "<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "'><img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' border='0'></a>"
				groupGraphsIcon = "<a href='../" & application("cartFolder") & "/group_menu.asp?gc=" & groupCode & "'><img src='../images/system/icon_system_graphs.gif' alt='Graphs' border='0'></a>"
				groupLeaderIcon = "<a href='leaders_edit.asp?ID=" & rsDB("ID") & "'><img src='../images/system/icon_system_leaders_edit.gif' border='0'></a>"
				
				subCountTotal = rsDB("asiCount") + rsDB("oasiCount") + rsDB("assetCount")
				if isNull(subCountTotal) or subCountTotal = "" then subCountTotal = 0
				subCountTotal = cInt(subCountTotal) ' all inventories submitted
				if subCountTotal = 0 then groupGraphsIcon = "&nbsp;" ' no records, do not display
				if subCountTotal = 0 then groupSummaryIcon = "&nbsp;" ' no records, do not display
				
				groupName = rsDB("groupName")
				if isNull(groupName) or groupName = "" then groupName = "No group name on file"
			'	if len(groupName) > 30 then groupName = left(groupName,28) & ".."
				if rsDB("groupTypeID") = 2 then groupName = groupName & "&nbsp;<font color=""#" & application("graphColor360") & """>(360&deg; feedback group)</font>"
				if rsDB("groupTypeID") = 3 then groupName = groupName & "&nbsp;<font color=""#" & application("graphColor360") & """>(A-360&deg; feedback group)</font>"
				
				if not(CBool(rsDB("activeRecord"))) then groupName = "<strike>" & groupName & "</strike>"
				groupNameLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='tableLink'><b>" & groupName & "</b></a>"
					
				groupLeader = getGroupLeaderName("",rsDB("ID"))
				if isNull(groupLeader) or groupLeader = "" then groupLeader = "No group leader name available"
				groupLeaderLink = "<a href='leaders_edit.asp?ID=" & rsDB("ID") & "' class='tableLink'>Group leader " & groupLeader & "</a>"
				
	'			+++++	Get 360 focal group record count info
				evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
	'			-1 = not a 360 group, 0 = valid 360 feedback group; no
	'			if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
				aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
	'			-1 = not a 360 group, 0 = valid 360 feedback group; no
	'			if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0
			
				groupInfo = getGroupCounts(rsDB("asiCount"),rsDB("oasiCount"),rsDB("assetCount"),rsDB("aspAsiCount"),rsDB("aspOasiCount"),evaluatorCount,rsDB("asiUsers"),rsDB("oasiUsers"),rsDB("assetUsers"),rsDB("aspAsiUsers"),rsDB("aspOasiUsers"),rsDB("asi360Users"),rsDB("aspAsi360Users"),aspEvalCount)	
			'	groupInfo = "<b>Actual</b> ASI:" & rsDB("asiCount") & " | OASI:" & rsDB("oasiCount") & " | ASSET:" & rsDB("assetCount") & " | <b>Expected:</b> ASI:" & rsDB("asiUsers") & " | OASI:" & rsDB("oasiUsers") & " | ASSET:" & rsDB("assetUsers") 
				 
				inventoryAccessLink = "&nbsp;"
				if rsDB("asiAllowed") or rsDB("oasiAllowed") or rsDB("assetAllowed") then inventoryAccessLink = "<a href='log.asp?search=yes&searchField=asiAllowed'><img src='../images/system/icon_system_asi.gif' width='18' height='18' border='0'></a>"

				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td valign='top' align='right'>" & groupCodeLink & "&nbsp;</td>" & chr(10))
			'	Response.Write("<td valign='top' height='20'>" & displayGroupIcon & "</td>" & chr(10))
				Response.Write("<td valign='top'>" & editGroupIcon & "</td>" & chr(10))
				Response.Write("<td valign='top'>" & groupSummaryIcon & "</td>" & chr(10))
				Response.Write("<td valign='top'>" & groupGraphsIcon & "</td>" & chr(10))
				Response.Write("<td valign='top'>" & groupLeaderIcon & "</td>" & chr(10))
				Response.Write("<td valign='top' align='right'>" & setDateV2(rsDB("dateUpdated")) & "&nbsp;&nbsp;</td>" & chr(10))
				Response.Write("<td valign='top'>" & groupNameLink & "<br>" & groupLeaderLink & "<br>" & groupInfo & "<br>&nbsp;</td>" & chr(10))
			'	Response.Write("<td valign='top'>" & groupNameLink & "<br>" & groupInfo & "</td>" & chr(10))
				Response.Write("<td valign='top'>" & inventoryAccessLink & "</td>" & chr(10))
				Response.Write("</tr>" & chr(10))

				rsDB.MoveNext
				
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
				
				itemCount = itemCount + 1
				if listCount <> 0 and itemCount => listCount then exit do
			loop
		end if
		rsDB.Close
		
		call closeTable(tableWidth,colSpan)' ../ssi/asi_record_display.asp
		
		Response.Write("<img src='../images/spacer.gif' width='10' height='10'><br>")

	end if ' session("adminAccess")
	
%>

<div align='center'><center>
<table width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='fontSmall'>
	<td>* Records are displayed on this page based on the last time a record was updated, not the original creation date.</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
'	<!--#include virtual='/ssi/functions_formatting.asp'-->
'	+++++	formatS will display a value and the singular or plural text supplied	
	function formatS(subValue,subSingular,subPlural) ' "month","months") ' v2 6/29/5
		if subValue = "" or isNull(subValue) or not isNumeric(subValue) then subValue = 0
		if subValue = 1 then
			
			formatS = formatNumber(subValue,0,-1,0,-1) & " " & subSingular ' v2 6/29/5
			else
				formatS = formatNumber(subValue,0,-1,0,-1) & " " & subPlural ' v2 6/29/5
		end if
	end function
%>