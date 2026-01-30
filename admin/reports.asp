<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

Response.Buffer = True
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
If Not Session("passAccess") Then Response.Redirect("login.asp?task=logout")
On Error Resume Next
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	+++++	Define page vars
frameName = "reports"
tableWidth = 600
colSpan = 3
pageTitle = "Reports"

Set rsDB  = Server.CreateObject("ADODB.Recordset")

If Request.QueryString("task") = "qtySold" Then
	oldColSpan = colSpan
	colSpan = 5
	Set rsDB  = Server.CreateObject("ADODB.Recordset")

	SQL = "SELECT TOP 50 items.activeRecord, items.itemID, items.itemNum, items.itemName, items.qtySold " & _
	      "FROM products.items WHERE itemID > 0 ORDER BY itemID"
	qtySoldCount = 0
	rCount = 0
	rowFormat = "tableFont"

	rsDB.Open SQL, productsConn, 1, 3
	If Not rsDB.BOF And Not rsDB.EOF Then
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")

		block1Heading = "<tr class='heading2'>" & vbCrLf & _
		                "  <td valign='bottom' colspan='" & colSpan-1 & "'>Re-calculate all product quantity sold values:</td>" & vbCrLf & _
		                "  <td valign='bottom'>&nbsp;</td></tr>" & vbCrLf

		block1Data = "<tr class='tableHeading2'>" & vbCrLf & _
		             "  <td align='center'>ID</td>" & vbCrLf & _
		             "  <td align='left'>&nbsp;Item #</td>" & vbCrLf & _
		             "  <td align='left'>&nbsp;Item name</td>" & vbCrLf & _
		             "  <td align='center'>New Qty.</td>" & vbCrLf & _
		             "  <td align='center'>Old Qty.</td></tr>" & vbCrLf

		Do Until rsDB.EOF
			itemID   = rsDB("itemID")
			If Not IsNumeric(itemID) Or itemID = "" Then itemID = 0
			itemNum  = rsDB("itemNum")
			itemName = rsDB("itemName")
			If IsNull(itemName) Or itemName = "" Then itemName = "No name on file"
			If Not CBool(rsDB("activeRecord")) Then itemName = "<strike>" & itemName & "</strike>"

			qtySold = rsDB("qtySold")
			If IsNull(qtySold) Then qtySold = 0
			originalQtySold = qtySold

			SQL = "SELECT SUM(itemQuantity) AS itemQuantity FROM records.orders " & _
			      "INNER JOIN records.orderDetails ON orders.orderID = orderDetails.orderID " & _
			      "WHERE orders.dateCancelled IS NULL AND orderDetails.itemID=" & itemID

			rsDB2.Open SQL, recordsConn, 0, 1
			itemQuantity = 0
			If Not rsDB2.BOF And Not rsDB2.EOF Then
				If Not IsNull(rsDB2("itemQuantity")) Then itemQuantity = CInt(rsDB2("itemQuantity"))
			End If
			rsDB2.Close

			If itemQuantity <> originalQtySold Then
				rsDB("qtySold") = itemQuantity
				rsDB.Update
				qtySoldCount = qtySoldCount + 1
			End If

			itemNameLink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemName & "</a>"

			block1Data = block1Data & "<tr class='" & rowFormat & "'>" & vbCrLf & _
			              "  <td>" & itemID & "</td>" & vbCrLf & _
			              "  <td>&nbsp;" & itemNum & "</td>" & vbCrLf & _
			              "  <td>&nbsp;" & itemNameLink & "</td>" & vbCrLf & _
			              "  <td align='center'>" & itemQuantity & "</td>" & vbCrLf & _
			              "  <td align='center'>" & originalQtySold & "</td>" & vbCrLf & _
			              "</tr>" & vbCrLf

			If rowFormat = "tableFont" Then
				rowFormat = "tableFont2"
			Else
				rowFormat = "tableFont"
			End If

			rCount = rCount + 1
			rsDB.MoveNext
		Loop
		msgCode = 1
	Else
		msgCode = 2
	End If
	rsDB.Close

	Select Case msgCode
		Case "1"
			msgText = "<img src='../images/system/icon_check.gif'>&nbsp;" & rCount & _
			          " product quantity sold values have been calculated and compared.<br>&nbsp;"
			If qtySoldCount = 0 Then
				msgText = msgText & "<img src='../images/system/icon_check.gif'>&nbsp;All product quantity sold values matched <font color='#009900'>exactly</font>. No values were re-calculated.<br>&nbsp;"
			Else
				msgText = msgText & "<img src='../images/system/icon_check.gif'>&nbsp;" & qtySoldCount & " product quantity sold values did not match and have been re-calculated <font color='#009900'>successfully</font>.<br>&nbsp;"
			End If
		Case "2"
			msgText = "<img src='../images/system/icon_ex.gif'>&nbsp;No items were found in the products database. <font color='#990000'>No actions were completed.</font><br>&nbsp;"
		Case Else
			msgText = ""
	End Select

	If msgText <> "" Then
		block1Heading = block1Heading & "<tr>" & vbCrLf & _
		                 "  <td colspan='" & colSpan & "' align='center'>&nbsp;<br>" & msgText & "</td>" & vbCrLf & _
		                 "</tr>" & vbCrLf
	End If

	block1html = "<div align='center'><center><table class='tableStyle2a' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth+4 & "'>" & block1Heading & block1Data & "</center></div></table>&nbsp;"
	colSpan = oldColSpan
End If

pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>

<html>
<head>
<title><%=Application("baseTitle")%><%=pageTitle%></title>
<link rel="stylesheet" href="../styles.css" type="text/css">
<style>
.editFormSelectFieldFormat {
	background-color: #eeeeee;
	font-family: arial, helvetica;
	font-size: 13px;
	height: 18px;
	width: 460px;
	border: 1px solid #6699CC;
}
</style>
</head>

<body>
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

<% Response.Write(block1html) %>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"></td>
    <td width='<%=tableWidth-20%>'></td>
  </tr>
  <tr class='heading2'><td colspan="<%=colSpan%>" height='22'>Database Status Reports</td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;<a href="reports_db_instruments.asp" class="linkMed">Inventory Databases Summary</a></td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;<a href="reports_db_log.asp" class="linkMed">Log Status</a></td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;<a href="reports_db_records.asp" class="linkMed">Accounts Status</a></td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;<a href="reports_db_admin.asp" class="linkMed">Admin Status</a></td></tr>
  <tr><td colspan='<%=colSpan%>'><img src='../images/spacer.gif' height='10'></td></tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0'>
  <tr class='heading2'><td colspan='<%=colSpan%>' height='22'>Database Activity Reports</td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;<a href="reports_db_activity.asp?week=last" class="linkMed">Last Weeks Activity</a></td></tr>
  <tr><td colspan='<%=colSpan%>'><img src='../images/spacer.gif' height='10'></td></tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0'>
  <tr class='heading2'><td colspan='<%=colSpan%>' height='22'>Group Summary Reports for Open Groups</td></tr>
  <form method='post' action='' name='editForm'>
  <tr><td colspan="<%=colSpan%>">
  <img src='../images/system/icon_system_reports_group.gif' width="18" height="18">&nbsp;
<%
Response.Write("<select class='editFormSelectFieldFormat' name='groupCode' onChange=""window.location.href='../tools/reports_group_summary.asp?gc='+document.editForm.groupCode.options[document.editForm.groupCode.selectedIndex].value;"">" & vbCrLf)
Response.Write("<option value=''>- Select a Group</option>" & vbCrLf)

SQL = "SELECT info.groupCode, info.ID, info.groupName, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.aspAsiUsers, infoInfo.aspOasiUsers, infoInfo.assetUsers, infoInfo.assetTaskUsers, infoInfo.assetPosUsers " & _
      "FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID " & _
      "WHERE dateClosed IS NULL AND activeRecord = 1 ORDER BY groupCode DESC"
rsDB.Open SQL, logConn, 1, 1
Do Until rsDB.EOF
	asiUsers = rsDB("asiUsers")
	oasiUsers = rsDB("oasiUsers")
	aspAsiUsers = rsDB("aspAsiUsers")
	aspOasiUsers = rsDB("aspOasiUsers")
	assetUsers = rsDB("assetUsers")
	assetTaskUsers = rsDB("assetTaskUsers")
	assetPosUsers = rsDB("assetPosUsers")

	Response.Write "<option value='" & rsDB("groupCode") & "'>Group " & rsDB("groupCode") & " " & rsDB("groupName")
	If asiUsers > 0 Or oasiUsers > 0 Or aspAsiUsers > 0 Or aspOasiUsers > 0 Or assetUsers > 0 Or assetTaskUsers > 0 Or assetPosUsers > 0 Then
		Response.Write " ("
		If asiUsers > 0 Then Response.Write " ASI's: " & asiUsers
		If oasiUsers > 0 Then Response.Write " | OASI's: " & oasiUsers
		If aspAsiUsers > 0 Then Response.Write " | A-ASI's: " & aspAsiUsers
		If aspOasiUsers > 0 Then Response.Write " | A-OASI's: " & aspOasiUsers
		If assetUsers > 0 Then Response.Write " | ASSET's: " & assetUsers
		If assetTaskUsers > 0 Then Response.Write " | ASSET-T's: " & assetTaskUsers
		If assetPosUsers > 0 Then Response.Write " | ASSET-P's: " & assetPosUsers
		Response.Write " )"
	End If
	Response.Write "</option>" & vbCrLf
	rsDB.MoveNext
Loop
rsDB.Close
Response.Write("</select></form>" & vbCrLf)
%>
</td></tr>
  <tr><td colspan='<%=colSpan%>'><img src='../images/spacer.gif' height='10'></td></tr>
</table>
</center></div>

<% If Session("adminAccess") Then %>
<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" border="0">
  <tr class="heading2"><td colspan="<%=colSpan%>" height="22">Website Performance Reports</td></tr>
  <tr><td colspan='<%=colSpan%>'><a href="../admin/stats.asp" class="linkMed"><img src='../images/system/icon_system_stats.gif' width="18" height="18">&nbsp;Visitor and Order Stats</a></td></tr>
  <tr><td colspan='<%=colSpan%>'><a href="http://smarterstats2.webcontrolcenter.com/default.aspx?txtSiteID=1156&txtUser=website&txtPass=stats" target="_blank" class="linkMed"><img src='../images/system/icon_system_stats.gif' width="18" height="18">&nbsp;Smarter Stats Full Web Log Reporting</a></td></tr>
  <tr><td colspan='<%=colSpan%>'><a href="../kb/keywords.asp" class="linkMed"><img src='../images/system/icon_system_keywords.gif' width="18" height="18">&nbsp;Targeted Keyword Phrases</a>&nbsp;&nbsp;&nbsp;<a href="../kb/keywords_edit.asp?ID=0" class="linkMed"><img src='../images/system/icon_system_keywords_new.gif' width="18" height="18">&nbsp;Add New Keyword Phrase</a></td></tr>
</table>
</center></div>
<% End If %>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0'>
  <tr class='heading2'><td colspan="<%=colSpan%>" height='22'>Lead Account Activity</td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;<a href="reports_leads.asp" class="linkMed">This week's activity</a>,&nbsp;<a href="reports_leads.asp?month=<%=Month(Date())%>" class="linkMed">This month's activity</a></td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;<a href="reports_leads.asp?week=last" class="linkMed">Last week's activity</a>,&nbsp;<a href="reports_leads.asp?month=last" class="linkMed">Last month's activity</a></td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;Select another month from <%=Year(Date())%>:
<%
For c = 1 To Month(Date())
	Response.Write("<a href='reports_leads.asp?month=" & c & "' class='linkSmall'>" & MonthName(c,1) & "</a> | ")
Next
%>
</td></tr>
  <tr><td colspan="<%=colSpan%>"><img src='../images/nav_dot.gif'>&nbsp;Select another month from <%=Year(Date())-1%>:
<%
For c = 1 To 12
	Response.Write("<a href='reports_leads.asp?month=" & c & "&year=last' class='linkSmall'>" & MonthName(c,1) & "</a> | ")
Next
%>
</td></tr>
  <tr><td colspan='<%=colSpan%>'><img src='../images/spacer.gif' height='10'></td></tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->
</body>
</html>
<%
Set rsDB = Nothing
Set rsDB2 = Nothing
%>
