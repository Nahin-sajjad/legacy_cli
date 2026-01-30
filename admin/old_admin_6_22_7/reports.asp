<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%

'	+++++	Define page vars
	frameName = "reports"
	tableWidth = 600
	colSpan = 3

	pageTitle = "Reports"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
	if Request.QueryString("task") = "qtySold" then ' Re-calculate all product quantity sold values
		oldColSpan = colSpan
		colSpan = 5
		set rsDB = Server.CreateObject("ADODB.Recordset")
'		 TOP 50
	'	SQL = "SELECT TOP 50 items.activeRecord, items.itemID, items.itemNum, items.itemName, items.qtySold FROM items"
		SQL = "SELECT items.activeRecord, items.itemID, items.itemNum, items.itemName, items.qtySold FROM items"
		SQL = SQL & " WHERE itemID>0 ORDER BY itemID LIMIT 50"
'		Response.Write("<br>SQL=" & SQL)
		qtySoldCount = 0
		rCount = 0
		rowFormat = "tableFont"
		rsDB.Open SQL, productsConn, 1,3
		if not rsDB.BOF and not rsDB.EOF then ' records found
			set rsDB2 = Server.CreateObject("ADODB.Recordset")
			
			block1Heading =					"<tr class='heading2'>" & chr(10)
			block1Heading = block1Heading & "  <td valign='bottom' colspan='" & colspan-1 & "'>Re-calculate all product quantity sold values:</td>" & chr(10)
			block1Heading = block1Heading & "  <td valign='bottom'>&nbsp;</td>" & chr(10)
			block1Heading = block1Heading & "</tr>" & chr(10)
	
			block1Data =			  "<tr class='tableHeading2'>" & chr(10)
			block1Data = block1Data & "  <td align='center' valign='bottom' height='18'>ID</td>" & chr(10)
			block1Data = block1Data & "  <td align='left' valign='bottom'>&nbsp;Item #</td>" & chr(10)
			block1Data = block1Data & "  <td align='left' valign='bottom'>&nbsp;Item name</td>" & chr(10)
			block1Data = block1Data & "  <td align='center' valign='bottom'>New Qty.</td>" & chr(10)
			block1Data = block1Data & "  <td align='center' valign='bottom'>Old Qty.</td>" & chr(10)
			block1Data = block1Data & "</tr>" & chr(10)
					
			while not rsDB.eof
				itemID = rsDB("itemID")
				if not isNumeric(itemID) or itemID = "" then itemID = 0
				itemNum = rsDB("itemNum")
				itemName = rsDB("itemName")
				if isNull(itemName) or itemName = "" then itemName = "No name on file"
'				if len(itemName) > 38 then itemName = left(itemName,37) & ".."
				if not rsDB("activeRecord") then itemName = "<strike>" & itemName & "</strike>"
	
				qtySold = rsDB("qtySold") ' field to be updated
				if isNull(qtySold) then qtySold = 0
				originalQtySold = qtySold ' save for a comparison
				
'				Get product count from records.mdb > orderDetails (use only un-cancelled orders)				
				SQL = "SELECT SUM(itemQuantity) AS itemQuantity FROM orders INNER JOIN orderDetails ON orders.orderID=orderDetails.orderID"
				SQL = SQL & "  WHERE orders.dateCancelled IS NULL AND orderDetails.itemID=" & itemID
'				Response.Write("<br>SQL=" & SQL)
		
				rsDB2.Open SQL, recordsConn, 0, 1
				itemQuantity = -1
				if not rsDB2.BOF and not rsDB2.EOF then itemQuantity = rsDB2("itemQuantity")
				rsDB2.Close
				if isNull(itemQuantity) then itemQuantity = 0
				
				qtySoldHtml = itemQuantity
				originalQtySoldHtml = originalQtySold
				
				if itemQuantity = 0 then
					itemName = "<font color='#990000'>" & itemName & "</font>"
					qtySoldHtml = "<font color='#990000'>" & qtySoldHtml & "</font>"
					originalQtySoldHtml = "<font color='#990000'>" & originalQtySoldHtml & "</font>"
				end if
				
				if itemQuantity <> originalQtySold then ' field will be updated
					qtySoldHtml = "<font color='#009900'>" & qtySoldHtml & "</font>"
					qtySoldCount = qtySoldCount + 1
				end if
				
				itemNameLink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemName & "</a>"
				
				block1Data = block1Data & "<tr class='" & rowFormat & "'>" & chr(10)
				block1Data = block1Data & "  <td>" & itemID & "</td>" & chr(10)
				block1Data = block1Data & "  <td>&nbsp;" & itemNum & "</td>" & chr(10)
				block1Data = block1Data & "  <td>&nbsp;" & itemNameLink & "</td>" & chr(10)
				block1Data = block1Data & "  <td align='center'>" & qtySoldHtml & "</td>" & chr(10)
				block1Data = block1Data & "  <td align='center'>" & originalQtySoldHtml & "</td>" & chr(10)
				block1Data = block1Data & "</tr>" & chr(10)
					
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			
				rsDB("qtySold") = itemQuantity
				rsDB.update
				rCount = rCount + 1
				rsDB.MoveNext ' products
			wend
			msgCode = 1
			else ' no records found
				msgCode = 2
		end if 
		rsDB.Close
		
'		+++++	Prepare status messages
		select case msgCode
			case "1"
				msgText = "<img src='../images/system/icon_check.gif'>&nbsp;" & rCount & " product quantity sold values have been calculated and compared.<br>&nbsp;"
				
				if qtySoldCount = 0 then
					msgText = msgText & "<img src='../images/system/icon_check.gif'>&nbsp;All product quantity sold values matched <font color='#009900'>exactly</font>. No values were re-calculated.<br>&nbsp;"
					else
						msgText = msgText & "<img src='../images/system/icon_check.gif'>&nbsp;" & qtySoldCount & " product quantity sold values did not match and have been re-calculated <font color='#009900'>successfully</font>.<br>&nbsp;"
				end if
				
			case "2"
				msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;No items were found in the products database. <font color='#990000'>No actions were completed.</font><br>&nbsp;"
			case else
				msgText = ""
		end select

		if msgText <> "" then
			block1Heading = block1Heading & "<tr>" & chr(10)
			block1Heading = block1Heading & "  <td colspan='" & colspan & "' align='center'>&nbsp;<br>" & msgText & "</td>" & chr(10)
			block1Heading = block1Heading & "</tr>" & chr(10)
		end if	
	
'		Assemble block
		block1html = "<div align='center'><center><table class='tableStyle2a' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth+4 & "'>" & block1Heading & block1Data & "</center></div></table>&nbsp;"
		
		colSpan = oldColSpan
	end if ' task = "qtySold"
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"

%>
 
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 18px; width: 460px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle1a' width='<%=tableWidth%>' cellpadding='0' cellspacing='0'>
  <tr class='heading1'>
	<td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
	<td width='20'><img src='../images/spacer.gif' width='20' height='1'></td>
  </tr>
  <tr class='heading1'>
    <td align='left' height='26'><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>
<%
	Response.Write(block1html)
%>
<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan="<%=colSpan%>" height='22'>Database Status Reports</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports_db_instruments.asp" class="linkMed">Inventory Databases Summary: ASI, OASI, ASSET and Database Composites</a></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports_db_log.asp" class="linkMed">Log Status: Group Log Information</a></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports_db_records.asp" class="linkMed">Accounts Status: Leads and Documents Information</a></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports_db_admin.asp" class="linkMed">Admin Status: ASI Administrator Information</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan='<%=colSpan%>' height='22'>Database Activity Reports</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports_db_activity.asp?week=last" class="linkMed">Last Weeks Activity</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan='<%=colSpan%>' height='22'>Group Summary Reports for Open Groups</td>
  </tr>
  <form method='post' action='' name='editForm'>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/system/icon_system_reports_group.gif' width="18" height="18">&nbsp;<%
'	display open groups select drop down menu
	response.write("<select class='editFormSelectFieldFormat' name='groupCode' onChange=""window.location.href='../tools/reports_group_summary.asp?gc='+document.editForm.groupCode.options[document.editForm.groupCode.selectedIndex].value;"">" & chr(10))
	response.write("<option value=''>- Select a Group</option>" & chr(10))
	
	SQL = "SELECT info.groupCode, info.ID, info.groupName, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers FROM info INNER JOIN infoInfo ON info.logID=infoInfo.logID WHERE dateClosed IS NULL AND activeRecord=true ORDER BY groupCode DESC"
'	Response.Write("<br>SQL=" & SQL )
	rsDB.Open SQL, logConn,1,1
	while not rsDB.eof
		asiUsers = Request.Form("asiUsers")
		oasiUsers = Request.Form("oasiUsers")
		assetUsers = Request.Form("assetUsers")
		
		Response.Write("<option value='" & rsDB("groupCode") & "'")
	'	if cStr(areaRepID) = cStr(rsDB("ID")) then Response.Write(" selected")
		Response.Write(">Group " & rsDB("groupCode") & " " & rsDB("groupName") & " (ASI's:" & rsDB("asiUsers") & " | OASI's:" & rsDB("oasiUsers") & " | ASSET's:" & rsDB("assetUsers") & ")</option>" & chr(10))
		rsDB.movenext
	wend
	rsDB.close
	Response.Write("</select></form>" & chr(10))
%>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<%
	if session("adminAccess") then
%>
<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+0%>" border="0" cellpadding="0" cellspacing="0">
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Website Performance Reports</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' height="22"><a href="../admin/stats.asp" class="linkMed"><img src='../images/system/icon_system_stats.gif' width="18" height="18" border='0'>&nbsp;Visitor and Order Stats</a></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' height="22"><a href="http://smarterstats2.webcontrolcenter.com/default.aspx?txtSiteID=1156&txtUser=website&txtPass=stats" target="_blank" class="linkMed"><img src='../images/system/icon_system_stats.gif' width="18" height="18" border='0'>&nbsp;Smarter Stats Full Web Log Reporting</a> (server ID: 1156,U: website, P: stats)</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>' height="22"><a href="../kb/keywords.asp" class="linkMed"><img src='../images/system/icon_system_keywords.gif' width="18" height="18" border='0'>&nbsp;Targeted Keyword Phrases</a>&nbsp;&nbsp;&nbsp;&nbsp;<a href="../kb/keywords_edit.asp?ID=0" class="linkMed"><img src='../images/system/icon_system_keywords_new.gif' width="18" height="18" border='0'>&nbsp;Add a New Targeted Keyword Phrase</a></td>
  </tr>
</table>
</center></div>
<%
	end if
%>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width='<%=tableWidth-20%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr class='heading2'>
	<td colspan="<%=colSpan%>" height='22'>Lead Account Activity</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports_leads.asp" class="linkMed">This weeks activity</a>,&nbsp;<a href="reports_leads.asp?month=<%=month(date())%>" class="linkMed">This months activity</a></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="reports_leads.asp?week=last" class="linkMed">Last weeks activity</a>,&nbsp;<a href="reports_leads.asp?month=last" class="linkMed">Last months activity</a></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;Select another month from <%=year(date())%>:&nbsp;<%
    for c = 1 to month(date())
		Response.Write("<a href='reports_leads.asp?month=" & c & "' class='linkSmall'>" & monthName(c,1) & "</a>  |  ")
	next
	%>	</td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;Select another month from <%=year(date())-1%>:&nbsp;<%
    for c = 1 to 12
		Response.Write("<a href='reports_leads.asp?month=" & c & "&year=last' class='linkSmall'>" & monthName(c,1) & "</a>  |  ")
	next
	%>	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
<%
	set rsDB = nothing
%>