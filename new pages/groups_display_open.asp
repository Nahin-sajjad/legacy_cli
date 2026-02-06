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

<body background="../images/background.gif" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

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
	function getGroupCounts(subAsi,subOasi,subAsset,subAsiUsers,subOasiUsers,subAssetUsers)
					
		if isNumeric(subAsi) and not isNull(subAsi) and subAsi > 0 then subAsi = "<font color='#" & application("graphColorAsiM") & "'>" & subAsi & "</font>" else subAsi = "0"
		if isNumeric(subOasi) and not isNull(subOasi) and subOasi > 0 then subOasi = "<font color='#" & application("graphColorOasiM") & "'>" & subOasi & "</font>" else subOasi = "0"
		if isNumeric(subAsset) and not isNull(subAsset) and subAsset > 0 then subAsset = "<font color='#" & application("graphColorAsset") & "'>" & subAsset & "</font>" else subAsset = "0"
					
		if isNumeric(subAsiUsers) and not isNull(subAsiUsers) and subAsiUsers > 0 then subAsiUsers = "<font color='#" & application("graphColorAsiM") & "'>" & subAsiUsers & "</font>" else subAsiUsers = "0"
		if isNumeric(subOasiUsers) and not isNull(subOasiUsers) and subOasiUsers > 0 then subOasiUsers = "<font color='#" & application("graphColorOasiM") & "'>" & subOasiUsers & "</font>" else subOasiUsers = "0"
		if isNumeric(subAssetUsers) and not isNull(subAssetUsers) and subAssetUsers > 0 then subAssetUsers = "<font color='#" & application("graphColorAsset") & "'>" & subAssetUsers & "</font>" else subAssetUsers = "0"
					
		getGroupCounts = "</b>Actual participants:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</b> ASI:" & subAsi & " | OASI:" & subOasi & " | ASSET:" & subAsset & "<br></b>Expected participants:&nbsp;</b> ASI:" & subAsiUsers & " | OASI:" & subOasiUsers & " | ASSET:" & subAssetUsers 
	end function
				
	if session("adminAccess") then
		asiCountRange = 10
		itemCount = 0
		
		Response.Write("<img src='../images/spacer.gif' width='10' height='10'><br>")
		
	'	SQL = "SELECT DISTINCT info.groupCode, info.ID, info.activeRecord, info.dateAdded, info.dateUpdated, info.groupName, info.asiAllowed, info.oasiAllowed, info.assetAllowed, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE dateClosed IS NULL AND (asiCount+" & asiCountRange & ") > asiUsers AND asiUsers <> 0 ORDER BY dateAdded DESC" '  AND activeRecord=true 
		SQL = "SELECT DISTINCT info.groupCode, info.ID, info.activeRecord, info.dateAdded, info.dateUpdated, info.dateEnd, info.dateCollected, info.groupName, info.asiAllowed, info.oasiAllowed, info.assetAllowed, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE dateClosed IS NULL ORDER BY dateEnd ASC, groupCode" '  AND activeRecord=true 
		rsDB.Open SQL, logConn, 1,3
		if not rsDB.EOF AND not rsDB.BOF then
%>
		<div align="center"><center>
		<table class='fontMed' border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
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
			'	groupName = "Group " & groupCode & ", " & groupName
				if not(CBool(rsDB("activeRecord"))) then groupName = "<strike>" & groupName & "</strike>"
				groupNameLink = "<a href='groups_display.asp?groupCode=" & groupCode & "' class='tableLink'><b>" & groupName & "</b></a>"
				
				groupLeader = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
				if isNull(groupLeader) or groupLeader = "" then groupLeader = "No group leader name available"
				groupLeaderLink = "<a href='leaders_edit.asp?ID=" & rsDB("ID") & "' class='tableLink'></b>Group leader " & groupLeader & "</b></a>"
			
'				groupLeaderPhone = getGroupLeaderPhone(rsDB("ID")) ' functions_record_display

				groupLeaderEmailIcon = addSpace(getGroupLeaderEmail(rsDB("ID"))) ' ../ssi/functions_record_display - &nbsp;
				if groupLeaderEmailIcon <> "&nbsp;" then groupLeaderEmailIcon = "<a href='mailto:" & groupLeaderEmailIcon & "?subject=" & Application("companyInitials") & ": Group " & groupCode & "," & groupName & "&body=Dear " & groupLeader & ",'><img src='../images/system/icon_system_emailer.gif' border='0' alt='Email'></a>"
				
				daysText = ""
				if not IsNull(rsDB("dateEnd")) then
					daysText = "is scheduled to <font color='#009900'>close in " & formatS(rsDB("dateEnd")-date(),"day ","days ") & "</font>"
					if date() > rsDB("dateEnd") then daysText = "was <font color='#990000'>scheduled to close " & formatS(date()-rsDB("dateEnd"),"day ago ","days ago ") & "</font>"
					if date() = rsDB("dateEnd") then daysText = "is scheduled to <font color='#CC6600'>close today </font>"
				end if
				
				groupDateInfo = "Group " & groupCode & " was opened on " & setDate(rsDB("dateCollected")) & " and " & daysText & "on " & setDate(rsDB("dateEnd"))
				if not IsNull(rsDB("dateEnd")) and date() > rsDB("dateEnd") then groupDateInfo = groupDateInfo & "<br><font color='#990000'><b>**THIS GROUP SHOULD BE CLOSED**</b></font>"
			'	groupDateInfo = groupDateInfo & "<br>"
				
				groupInfo = getGroupCounts(rsDB("asiCount"),rsDB("oasiCount"),rsDB("assetCount"),rsDB("asiUsers"),rsDB("oasiUsers"),rsDB("assetUsers"))	
			'	groupInfo = "<b>Actual</b> ASI:" & rsDB("asiCount") & " | OASI:" & rsDB("oasiCount") & " | ASSET:" & rsDB("assetCount") & " | <b>Expected:</b> ASI:" & rsDB("asiUsers") & " | OASI:" & rsDB("oasiUsers") & " | ASSET:" & rsDB("assetUsers") 
				
'				+++++	Group open with no invoice by default, display Close group icon
				invoiceIDLink = "<a href='groups_close.asp?gc=" & groupCode & "' class='tableLink' target='main'><img src='../images/system/icon_system_close_group.gif' width='14' height='14' border='0' alt='Close group'>Close group " & groupCode & "</a>"
		'		if not isNull(rsDB("dateClosed")) then ' group closed, display Add new invoice
		'			invoiceIDLink = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "&gc=" & groupCode & "' target='main'><img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0' alt='New order'></a>"
		'		end if
			'	, info.dateClosed
				lastInvoiceID = getInvoiceIDfromGroupCode(groupCode) ' check for invoice on file
				if lastInvoiceID > 0 then invoiceIDLink = invoiceIDLink & "<br><a href='orders_display.asp?orderID=" & lastInvoiceID & "' class='tableLink' target='main'><img src='../images/system/icon_system_orders_display.gif' width='14' height='14' border='0' alt='View invoice'>View invoice #" & lastInvoiceID & "</a>"
	
				inventoryAccessLink = "&nbsp;"
				if rsDB("asiAllowed") or rsDB("oasiAllowed") or rsDB("assetAllowed") then inventoryAccessLink = "<a href='log.asp?search=yes&searchField=asiAllowed'><img src='../images/system/icon_check.gif' width='18' height='18' border='0'></a>"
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
				Response.Write("<td valign='top' colspan='3'>" & groupLeaderLink & "<br>" & groupDateInfo & "<br>" & groupInfo & "<br>" & invoiceIDLink & "<br>&nbsp;</td>" & chr(10))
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