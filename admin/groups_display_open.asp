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
	
	pageTitle = "Open Groups"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	Set rsDB2 = Server.CreateObject("ADODB.Recordset")
	
'	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageIconHtml = "<img src='../images/system/icon_system_log.gif' width='18' height='18' border='0'>"

	If Request.ServerVariables("Request_Method") = "POST" Then
		if ( Request.Form("displayAdminGroups") = "checked" ) then
			Response.Cookies("displayAdminGroups")="checked"
		Else
			Response.Cookies("displayAdminGroups")=""
		end if
	end if
	displayAdminGroups = Request.Cookies("displayAdminGroups")

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<script src="/Scripts/jquery/js/jquery-1.8.2.js"></script>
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
<style>
label {
  display: block;
  padding-left: 15px;
  text-indent: -15px;
}
input {
  width: 13px;
  height: 13px;
  padding: 0;
  margin:0;
  vertical-align: bottom;
  position: relative;
  top: -1px;
  *overflow: hidden;
}
body{
	margin-top: 10px;

}
#wrapper{
	display: none;
}
</style>

</head>

<body>
<div id="wrapper">

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr>
	<td width="<%=tableWidth-80%>"><img src="../images/spacer.gif" width="<%=tableWidth-80%>" height="1"></td>
	<td width="80"><img src="../images/spacer.gif" width="80" height="1"></td>
  </tr>
  <tr class="heading1">
    <td class='tableStyle2aDiv' align="left" height='26'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align="right" valign="bottom"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<%
	function getGroupCounts(subAsi,subOasi,subAsset,subTaskAsset,subPosAsset,sub360,subAsiUsers,subOasiUsers,subAssetUsers,subTaskAssetUsers,subPosAssetUsers,subAspAsi,subAspOasi,subAsp360,subAspAsiUsers,subAspOasiUsers,subAsi360Users,subAspAsi360Users)
					
		if isNumeric(subAsi) and not isNull(subAsi) and subAsi > 0 then subAsi = "<font color='#" & application("graphColorAsiM") & "'>" & subAsi & "</font>" else subAsi = "0"
		if isNumeric(subAspAsi) and not isNull(subAspAsi) and subAspAsi > 0 then subAspAsi = "<font color='#" & application("graphColorAsiM") & "'>" & subAspAsi & "</font>" else subAspAsi = "0"
		if isNumeric(subOasi) and not isNull(subOasi) and subOasi > 0 then subOasi = "<font color='#" & application("graphColorOasiM") & "'>" & subOasi & "</font>" else subOasi = "0"
		if isNumeric(subAspOasi) and not isNull(subAspOasi) and subAspOasi > 0 then subAspOasi = "<font color='#" & application("graphColorOasiM") & "'>" & subAspOasi & "</font>" else subAspOasi = "0"
		if isNumeric(subAsset) and not isNull(subAsset) and subAsset > 0 then subAsset = "<font color='#" & application("graphColorAsset") & "'>" & subAsset & "</font>" else subAsset = ""
		if isNumeric(subTaskAsset) and not isNull(subTaskAsset) and subTaskAsset > 0 then subTaskAsset = "<font color='#" & application("graphColorAsset") & "'>" & subTaskAsset & "</font>" else subTaskAsset = "0"
		if isNumeric(subPosAsset) and not isNull(subPosAsset) and subPosAsset > 0 then subPosAsset = "<font color='#" & application("graphColorAsset") & "'>" & subPosAsset & "</font>" else subPosAsset = "0"
		if sub360 > -1 then sub360html = "<font color='#" & application("graphColor360") & "'>" & sub360 & "</font>" else sub360html = "0"
		if subAsp360 > -1 then subAsp360html = "<font color='#" & application("graphColor360") & "'>" & subAsp360 & "</font>" else subAsp360html = "0"
					
		if isNumeric(subAsiUsers) and not isNull(subAsiUsers) and subAsiUsers > 0 then subAsiUsers = "<font color='#" & application("graphColorAsiM") & "'>" & subAsiUsers & "</font>" else subAsiUsers = "0"
		if isNumeric(subAspAsiUsers) and not isNull(subAspAsiUsers) and subAspAsiUsers > 0 then subAspAsiUsers = "<font color='#" & application("graphColorAsiM") & "'>" & subAspAsiUsers & "</font>" else subAspAsiUsers = "0"
		if isNumeric(subOasiUsers) and not isNull(subOasiUsers) and subOasiUsers > 0 then subOasiUsers = "<font color='#" & application("graphColorOasiM") & "'>" & subOasiUsers & "</font>" else subOasiUsers = "0"
		if isNumeric(subAspOasiUsers) and not isNull(subAspOasiUsers) and subAspOasiUsers > 0 then subAspOasiUsers = "<font color='#" & application("graphColorOasiM") & "'>" & subAspOasiUsers & "</font>" else subAspOasiUsers = "0"
		if isNumeric(subAssetUsers) and not isNull(subAssetUsers) and subAssetUsers > 0 then subAssetUsers = "<font color='#" & application("graphColorAsset") & "'>" & subAssetUsers & "</font>" else subAssetUsers = ""
		if isNumeric(subTaskAssetUsers) and not isNull(subTaskAssetUsers) and subTaskAssetUsers > 0 then subTaskAssetUsers = "<font color='#" & application("graphColorAsset") & "'>" & subTaskAssetUsers & "</font>" else subTaskAssetUsers = "0"
		if isNumeric(subPosAssetUsers) and not isNull(subPosAssetUsers) and subPosAssetUsers > 0 then subPosAssetUsers = "<font color='#" & application("graphColorAsset") & "'>" & subPosAssetUsers & "</font>" else subPosAssetUsers = "0"
		if sub360 > -1 and isNumeric(subAsi360Users) and not isNull(subAsi360Users) and subAsi360Users > 0 then subAsi360Users = "<font color='#" & application("graphColor360") & "'>" & subAsi360Users & "</font>" else subAsi360Users = "0"
		if subAsp360 > -1 and isNumeric(subAspAsi360Users) and not isNull(subAspAsi360Users) and subAspAsi360Users > 0 then subAspAsi360Users = "<font color='#" & application("graphColor360") & "'>" & subAspAsi360Users & "</font>" else subAspAsi360Users = "0"
		
		spcs="&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
		spcs=spcs & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;"
		getGroupCounts = "<b>Actual participants:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</b> ASI:" & subAsi & " | OASI:" & subOasi & " | A-ASI:" & subAspAsi & " | A-OASI:" & subAspOasi
		getGroupCounts = getGroupCounts & "<br />" & spcs
		if subAsset <> "" then getGroupCounts = getGroupCounts & "ASSET:" & subAsset & " | "
		getGroupCounts = getGroupCounts & "ASSET-T:" & subTaskAsset & " | ASSET-P:" & subPosAsset
		if sub360 > -1 or subAsp360 > -1 then getGroupCounts = getGroupCounts & " | 360 Eval:" & sub360html & " | A-360 Eval:" & subAsp360html
		getGroupCounts = getGroupCounts & "<br><b>Expected participants:&nbsp;</b> ASI:" & subAsiUsers & " | OASI:" & subOasiUsers & " | A-ASI:" & subAspAsiUsers & " | A-OASI:" & subAspOasiUsers
		getGroupCounts = getGroupCounts & "<br />" & spcs
		if subAssetUsers <> "" then getGroupCounts = getGroupCounts & "ASSET:" & subAssetUsers & " | "
		getGroupCounts = getGroupCounts & "ASSET-T:" & subTaskAssetUsers & " | ASSET-P:" & subPosAssetUsers
		if sub360 > -1 or subAsp360 > -1 then getGroupCounts = getGroupCounts & " | 360 Eval:" & subAsi360Users & " | A-360 Eval:" & subAspAsi360Users
	end function
				
	if session("adminAccess") then
		asiCountRange = 10
		itemCount = 0
		
		Response.Write("<img src='../images/spacer.gif' width='10' height='10'><br>")
		
	'	SQL = "SELECT DISTINCT info.groupCode, info.ID, info.activeRecord, info.dateAdded, info.dateUpdated, info.groupName, info.asiAllowed, info.oasiAllowed, info.assetAllowed, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE dateClosed IS NULL AND (asiCount+" & asiCountRange & ") > asiUsers AND asiUsers <> 0 ORDER BY dateAdded DESC" '  AND activeRecord=true 
		SQL0 = "SELECT DISTINCT info.groupCode, info.ID, info.activeRecord, info.dateAdded, info.dateUpdated, info.dateEnd, info.dateCollected, info.groupName, info.groupTypeID, info.asiAllowed, info.oasiAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.assetAllowed, infoInfo.asiCount, infoInfo.aspAsiCount, infoInfo.oasiCount, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.asiUsers, infoInfo.aspAsiUsers, infoInfo.oasiUsers, infoInfo.aspOasiUsers, infoInfo.assetUsers, infoInfo.assetTaskUsers, infoInfo.assetPosUsers, infoInfo.asi360Users, infoInfo.aspAsi360Users FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE dateClosed IS NULL and (groupCode < 9000 or groupCode > 9999) ORDER BY dateEnd ASC, groupCode" '  AND activeRecord=true 
		SQL1 = "SELECT DISTINCT info.groupCode, info.ID, info.activeRecord, info.dateAdded, info.dateUpdated, info.dateEnd, info.dateCollected, info.groupName, info.groupTypeID, info.asiAllowed, info.oasiAllowed, info.aspAsiAllowed, info.aspOasiAllowed, info.assetAllowed, infoInfo.asiCount, infoInfo.aspAsiCount, infoInfo.oasiCount, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.asiUsers, infoInfo.aspAsiUsers, infoInfo.oasiUsers, infoInfo.aspOasiUsers, infoInfo.assetUsers, infoInfo.assetTaskUsers, infoInfo.assetPosUsers, infoInfo.asi360Users, infoInfo.aspAsi360Users FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE dateClosed IS NULL ORDER BY dateEnd ASC, groupCode" '  AND activeRecord=true 
		if (displayAdminGroups = "checked") then
			SQL = SQL1
		else
			SQL = SQL0
		end if
		rsDB.Open SQL, logConn, 1,3
		if not rsDB.EOF AND not rsDB.BOF then
%>
		<div align="center"><center>
		<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
		  <tr>
		    <td colspan="8">
				<form action="groups_display_open.asp" method="post">
				 <label><p class="fontSmall"><input type="checkbox" name="displayAdminGroups" value="checked" onChange="this.form.submit()" <%=displayAdminGroups%>> Display 9000 range "administrative groups"</p></label>
				</form> 	
			</td>
		  </tr>
		  <tr>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
			<td width="60"><img src="../images/spacer.gif" width="60" height="1"></td>
			<td width="<%=tableWidth-180%>"><img src="../images/spacer.gif" width="<%=tableWidth-180%>" height="1"></td>
			<td width="20"><img src="../images/spacer.gif" width="20" height="1"></td>
		  </tr>
<%
			rowFormat = "tableFont"
			do while not rsDB.EOF
				groupCode = rsDB("groupCode")
				groupCodeLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='tableLinkColored'><b>Group " & groupCode & "</b></a>"
			'	displayGroupIcon = "<a href='groups_display.asp?groupCode=" & groupCode & "'><img src='../images/system/icon_system_log_display.gif' border='0'></a>"
				editGroupIcon = "<a href='log_edit.asp?gc=" & groupCode & "' title='Edit Group Log'><img src='../images/system/icon_system_log_edit.gif' alt='Edit Group Log' border='0'></a>"
				groupSummaryIcon = "<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' title='Group Summary Report'><img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' border='0'></a>"
				groupGraphsIcon = "<a href='../" & application("cartFolder") & "/group_menu.asp?gc=" & groupCode & "'><img src='../images/system/icon_system_graphs.gif' alt='Graphs' border='0'></a>"
				groupLeaderIcon = "<a href='leaders_edit.asp?ID=" & rsDB("ID") & "'><img src='../images/system/icon_system_leaders_edit.gif' border='0'></a>"
				
				subCountTotal = rsDB("asiCount") + rsDB("oasiCount") + rsDB("assetCount") + rsDB("aspAsiCount") + rsDB("aspOasiCount")
				if isNull(subCountTotal) or subCountTotal = "" then subCountTotal = 0
				subCountTotal = cInt(subCountTotal) ' all inventories submitted
				if subCountTotal = 0 then groupGraphsIcon = "&nbsp;" ' no records, do not display
				if subCountTotal = 0 then groupSummaryIcon = "&nbsp;" ' no records, do not display
				
				groupName = rsDB("groupName")
				if isNull(groupName) or groupName = "" then groupName = "No group name on file"
			'	if len(groupName) > 30 then groupName = left(groupName,28) & ".."
			'	groupName = "Group " & groupCode & ", " & groupName
				if rsDB("groupTypeID") = 2 then groupName = groupName & "&nbsp;<font color=""#" & application("graphColor360") & """>(360&deg; feedback group)</font>"
				if not(CBool(rsDB("activeRecord"))) then groupName = "<strike>" & groupName & "</strike>"
				groupNameLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='tableLink'><b>" & groupName & "</b></a>"
				
				groupLeader = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
				if isNull(groupLeader) or groupLeader = "" then groupLeader = "No group leader name available"
				groupLeaderLink = "<a href='leaders_edit.asp?ID=" & rsDB("ID") & "' class='tableLink'></b>Group leader " & groupLeader & "</b></a>"
			
'				groupLeaderPhone = getGroupLeaderPhone(rsDB("ID")) ' functions_record_display

				groupLeaderEmailIcon = addSpace(getGroupLeaderEmail(rsDB("ID"))) ' ../ssi/functions_record_display - &nbsp;
				if groupLeaderEmailIcon <> "&nbsp;" then groupLeaderEmailIcon = "<a href='mailto:" & groupLeaderEmailIcon & "?subject=" & Application("companyInitials") & ": Group " & groupCode & "," & Replace(groupName,  "'", "") & "&body=Dear " & groupLeader & ",' title='Email Group Leader'><img src='../images/system/icon_system_emailer.gif' border='0' alt='Email Group Leader'></a>"
				
				daysText = ""
				if not IsNull(rsDB("dateEnd")) then
					dim countDays
					countDays = Replace(datediff("d",rsDB("dateEnd"),date()),"-","")
					dateEndFormatted = CDate(FormatDateTime(rsDB("dateEnd"),vbgeneraldate))
					daysText = "is scheduled to <font color='#009900'>close in " & formatS(countDays,"day ","days ") & "</font>"
					if date() > dateEndFormatted then
						daysText = "was <font color='#990000'>scheduled to close " & formatS(countDays,"day ago ","days ago ") & "</font>"
					end if
					if date() = rsDB("dateEnd") then daysText = "is scheduled to <font color='#CC6600'>close today </font>"
				end if
				
				groupDateInfo = "Group " & groupCode & " was opened on " & setDate(FormatDateTime(rsDB("dateCollected"))) & " and " & daysText & "on " & dateEndFormatted
				
'				+++++	Get 360 focal group record count info
				evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
'				if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
				aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
'				if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0
'				-1 = not a 360 group, 0 = valid 360 feedback group; no evaluators, 1+ = evaluators on file

				groupInfo = getGroupCounts(rsDB("asiCount"),rsDB("oasiCount"),rsDB("assetCount"),rsDB("assetTaskCount"),rsDB("assetPosCount"),evaluatorCount,rsDB("asiUsers"),rsDB("oasiUsers"),rsDB("assetUsers"),rsDB("assetTaskUsers"),rsDB("assetPosUsers"),rsDB("aspAsiCount"),rsDB("aspOasiCount"),aspEvalCount,rsDB("aspAsiUsers"),rsDB("aspOasiUsers"),rsDB("asi360Users"),rsDB("aspAsi360Users"))	
			'	groupInfo = "<b>Actual</b> ASI:" & rsDB("asiCount") & " | OASI:" & rsDB("oasiCount") & " | ASSET:" & rsDB("assetCount") & " | <b>Expected:</b> ASI:" & rsDB("asiUsers") & " | OASI:" & rsDB("oasiUsers") & " | ASSET:" & rsDB("assetUsers") 
				
'				+++++	Group open with no invoice by default, display Close group icon
				invoiceIDLink = "<a href='groups_close.asp?gc=" & groupCode & "' class='tableLink' target='main'><img src='../images/system/icon_system_close_group.gif' width='14' height='14' border='0' alt='Close group'>Close group " & groupCode & "</a>"
		'		if not isNull(rsDB("dateClosed")) then ' group closed, display Add new invoice
		'			invoiceIDLink = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "&gc=" & groupCode & "' target='main'><img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0' alt='New order'></a>"
		'		end if
				
				closeGroupNote = ""
				if not IsNull(rsDB("dateEnd")) and date() > dateEndFormatted then closeGroupNote = "<font color='#990000'><b>**THIS GROUP SHOULD BE CLOSED**</b></font><br>"
			
				lastInvoiceID = getInvoiceIDfromGroupCode(groupCode) ' check for invoice on file
				if lastInvoiceID > 0 then invoiceIDLink = invoiceIDLink & "<br><a href='orders_display.asp?orderID=" & lastInvoiceID & "' class='tableLink' target='main'><img src='../images/system/icon_system_orders_display.gif' width='14' height='14' border='0' alt='View invoice'>View invoice #" & lastInvoiceID & "</a>"
	
				inventoryAccessLink = "&nbsp;"
				if rsDB("asiAllowed") or rsDB("oasiAllowed") or rsDB("assetAllowed") or rsDB("aspAsiAllowed") or rsDB("aspOasiAllowed") then inventoryAccessLink = "<a href='log.asp?search=yes&searchField=asiAllowed'><img src='../images/system/icon_check.gif' width='18' height='18' border='0'></a>"
 				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td valign='top' colspan='4'>" & groupCodeLink & "&nbsp;</td>" & chr(10))
			'	Response.Write("<td valign='top' height='20'>" & displayGroupIcon & "</td>" & chr(10))
				Response.Write("<td valign='top' rowspan='2'>&nbsp;<br>" & groupLeaderEmailIcon & "</td>" & chr(10)) ' groupLeaderIcon
			'	Response.Write("<td valign='top' align='right'>" & setDate(rsDB("dateAdded")) & "&nbsp;&nbsp;</td>" & chr(10))
				Response.Write("<td valign='top' colspan='3'>" & groupNameLink & "</td>" & chr(10))
			'	Response.Write("<td valign='top'>" & inventoryAccessLink & "</td>" & chr(10))
				Response.Write("</tr>" & chr(10))

				Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("<td valign='top'>" & editGroupIcon & "</td>" & chr(10))
				Response.Write("<td valign='top'>" & groupSummaryIcon & "</td>" & chr(10))
				Response.Write("<td valign='top'>" & groupGraphsIcon & "</td>" & chr(10))
				Response.Write("<td valign='top'>&nbsp;</td>" & chr(10))
		'		Response.Write("<td valign='top'>&nbsp;</td>" & chr(10))
				Response.Write("<td valign='top' colspan='3'>" & groupLeaderLink & "<br>" & groupDateInfo & "<br>" & groupInfo & "<br>" & closeGroupNote & invoiceIDLink & "<br>&nbsp;</td>" & chr(10))
				Response.Write("</tr>" & chr(10))

				rsDB.MoveNext
				
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
				
				itemCount = itemCount + 1
			'	if listCount <> 0 and itemCount => listCount then exit do
			loop			
		
			call closeTable(tableWidth,colSpan)' ../ssi/asi_record_display.asp
		
			Response.Write("<img src='../images/spacer.gif' width='10' height='10'><br>")
					
		end if
		rsDB.Close
	end if
	
%>

<div align='center'><center>
<table width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='fontSmall'>
	<td>* Records are displayed on this page based on the last time a record was updated, not the original creation date.</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->
<script type="text/javascript">
$(document).ready(function () {
    $('#wrapper').fadeIn(400).removeClass('hidden');
});
</script>
</div>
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