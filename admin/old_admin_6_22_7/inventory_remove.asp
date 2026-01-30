<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	This page used in place of standard _update.asp file

	Response.Buffer = true
	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/asi_record_display.asp'-->
	
<%
'	+++++	Define page vars
	tableWidth = 600
	colSpan = 2

	pageTitle = "Remove Records"
	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading' target='main'>Inventories:</a>&nbsp;"
	
	pageIconHtml = "<img src='../images/system/icon_system_asi_delete.gif' width='18' height='18' border='0'>"

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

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
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class='heading2'>
    <td width="20"><img src='../images/spacer.gif' width="20" height="1"></td><!--  -->
    <td width='<%=tableWidth%>'><img src='../images/spacer.gif' width='<%=tableWidth-20%>' height='1'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><b>The following inventories have been de-activated:</b><ul>
<%

	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDB2 = Server.CreateObject("ADODB.Recordset")
	
	if Request.QueryString("task") = "remove" then ' remove selected item(s)
		for c = 1 to Request.Form.Count '  Search form for items to delete
			ID = Request.Form.Item(c)			
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 and session("adminAccess") then
	'		if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then
				if right(ID,6) = "999999" then ' asset record
					ID = left(ID,len(ID)-6)
	'				Response.Write("<br>ID=" & ID )
					SQL = "SELECT contact.ID, contact.activeRecord, contact.groupCode, contact.firstName, contact.lastName, contact.dateDeleted, contact.deletedByAdminID, contact.assetTitle FROM contact WHERE ID = " & ID
	'				Response.Write("<br>SQL=" & SQL )
					rsDB.Open SQL, assetConn, 1, 3
					if not rsDB.BOF and not rsDB.EOF then
						firstName = rsDB("firstName")
						lastName = rsDB("lastName")
						fullName = firstName & " " & lastName
						fullName = fullName & " : " & rsDB("assetTitle")
						groupCode = rsDB("groupCode")
						lblVersion = "13A"
						
		'				De-Activate record - Do not set groupCode to 0
		'				Leave dateUpdated as it is
						rsDB("activeRecord") = false
						rsDB("dateDeleted") = date()					
						rsDB("deletedByAdminID") = session("adminID")
						
					end if ' if not rsDB.BOF and not rsDB.EOF then
					
					else ' regular record
						SQL = "SELECT contact.ID, contact.activeRecord, contact.groupCode, contact.firstName, contact.lastName, contact.dateDeleted, contact.deletedByAdminID, contact.lblVersion FROM contact WHERE ID = " & ID
				'		Response.Write("<br>SQL=" & SQL )
						rsDB.Open SQL, instConn, 1, 3
						if not rsDB.BOF and not rsDB.EOF then
							firstName = rsDB("firstName")
							lastName = rsDB("lastName")
							fullName = firstName & " " & lastName
							groupCode = rsDB("groupCode")
							lblVersion = rsDB("lblVersion")
						
		'					De-Activate record - Do not set groupCode to 0
		'					Leave dateUpdated as it is
							rsDB("activeRecord") = false
							rsDB("dateDeleted") = date()					
							rsDB("deletedByAdminID") = session("adminID")
							
						end if ' if not rsDB.BOF and not rsDB.EOF then
				end if
				rsDB.Update
				rsDB.Close
				
				delCount = delCount + 1
				Response.Write("<li>ID #" & ID & " " & lblVersion & " : " & fullName & ": <a href='groups_display.asp?groupCode=" & groupCode & "' class='linkMed' target='main'>Group " & groupCode & "</a></li>")
				
				rsDB.Open "SELECT info.groupCode, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.assetCount FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE groupCode=" & groupCode, logConn,1,3
				if not rsDB.EOF then call setCount(groupCode,false) ' ../ssi/asi_record_display.asp
				rsDB.Close
				
			end if ' isNumeric(ID)
		next
	end if ' task = "remove"

	Set rsDB = Nothing
	Set rsDB2 = Nothing
%>
	  </ul>
	</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>