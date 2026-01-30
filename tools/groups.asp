<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
'	if not session("memberAccess") then Response.Redirect("account_login.asp?task=logout")
'	if not session("memberAccess") or session("accountType") <> 2 then Response.Redirect("account_login.asp?task=logout")
	if not session("passAccess") then
		if not session("memberAccess") and not session("passAccess") then response.Redirect("account_login.asp?task=logout")
		if session("memberAccess") and session("accountType") <> 2 then response.Redirect("account_login.asp?task=logout")
	end if
	
'	+++++	Define page vars
	frameName = "groups"
	extraWidth = 20
	tableWidth = 792 - extraWidth
	colSpan = 2

	pageTitle = "Groups"
	basePageTitle = "<a href='account.asp' class='linkHeading'>CLI Certified Practitioners' Resource Center:</a>&nbsp;"

	pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<!--#include virtual='/ssi/responsive/head3.asp'-->
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body>
<!--#include virtual='/ssi/navBarRC.asp'-->

<div align='center'><center>
<table class='tableStyle1i' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2i" align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
  <tr>
	<td width="<%=tableWidth%>"><img src='../images/spacer.gif' width="<%=tableWidth%>" height="1"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><font class="fontLarge"><b>All groups assigned to <%=session("memberName")%></b></font></td>
  </tr>
<%	call hr() %>
  <tr>
	<td colspan="<%=colSpan%>">
	<table class='fontSmall' align='center' border='0' cellpadding='2' cellspacing='0' width='100%'>
 <%
	oldColSpan = colSpan
	colSpan = 6
	
  	if session("memberID") > 0 then ' List groups assigned to this account
		groupCount = 0
	'	SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed, info.asiUsers, info.oasiUsers, info.assetUsers, info.asiCount, info.oasiCount, info.assetCount FROM info WHERE ID=" & session("memberID") & " ORDER BY  groupCode DESC, dateClosed ASC"
		'add nonbinary 01172020
		SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers, infoInfo.aspAsiUsers, infoInfo.aspOasiUsers, infoInfo.asi360Users, infoInfo.aspAsi360Users, infoInfo.assetTaskUsers, infoInfo.assetPosUsers, infoInfo.asiCount, infoInfo.asiCountM, infoInfo.asiCountF, infoInfo.asiCountN, infoInfo.asiCountU, infoInfo.oasiCount, infoInfo.aspAsiCount, infoInfo.aspAsiCountM, infoInfo.aspAsiCountF, infoInfo.aspAsiCountU, infoInfo.aspOasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.asi360CountM,  infoInfo.asi360CountF, infoInfo.asi360CountU,  infoInfo.asi360CountU, infoInfo.aspAsi360Count FROM log.info INNER JOIN log.infoInfo ON info.logID = infoInfo.logID WHERE (ID=" & session("memberID") & ") AND (info.activeRecord <> '0') ORDER BY  groupCode DESC, dateClosed ASC"
'		Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, logConn,1,1
		if not rsDB.BOF and not rsDB.EOF then ' display records
			groupCount = groupCount + 1 ' count records displayed only
			rowFormat = "tableFont"
			singleStyle = "style='background-color: #eeeeee;'"
			while not rsDB.EOF
				logID = rsDB("logID")
					
				groupCode = rsDB("groupCode")
				groupCodeHtml = groupCode
				if (rsDB("activeRecord") = "0") then groupCodeHtml = "<strike>" & groupCode & "</strike>"
					
				groupName = rsDB("groupName")
				groupNameHtml = groupName
				if (rsDB("activeRecord") = "0") then 
					groupNameHtml = "<strike>" & groupName & "</strike>"
				end if
					
				if not isNull(rsDB("dateClosed")) then
					groupCodeHtml = "<font color='#666'>" & groupCodeHtml & "</font>"
					groupNameHtml = "<font color='#666'>" & groupNameHtml & "</font>"
				end if

				groupDisplayLink = "<a href='reports_group_summary6.asp?gc=" & groupCode & "' class='linkMed'>"
				summaryReportLink = "<a href='reports_group_summary6.asp?gc=" & groupCode & "' class='linkMed'>"
				
				asiUsers = rsDB("asiUsers") + rsDB("oasiUsers") + rsDB("assetUsers") + rsDB("aspAsiUsers") + rsDB("aspOasiUsers") + rsDB("asi360Users") + rsDB("aspAsi360Users") + rsDB("assetTaskUsers") + rsDB("assetPosUsers")
				totalCount = rsDB("asiCount") + rsDB("oasiCount") + rsDB("assetCount") + rsDB("assetTaskCount") + rsDB("assetPosCount") + rsDB("aspAsiCount") + rsDB("aspOasiCount") + rsDB("asi360CountM") + rsDB("asi360CountF") + rsDB("asi360CountU") + rsDB("aspAsi360Count")
				
				activeGroupStatus = " <font color='#009900'>Group Open</font>" ' | <a href='group_close.asp?gc=" & groupCode & "' class='linkSmall'>Close group</a>"
				if not isNull(rsDB("dateClosed")) then activeGroupStatus = " <font color='#000000'>Group closed</font> " & rsDB("dateClosed")
				
				groupExpected = "Expected: " & asiUsers
				groupActual = "Actual: " & totalCount
				
				Response.Write("  <tr class='" & rowFormat & "'>" & chr(10))
				Response.Write("	<td width='' align='right'>" & groupDisplayLink & groupCodeHtml & "</a>&nbsp;&nbsp;</td>" & chr(10))
				Response.Write("	<td width=''>" & groupDisplayLink & groupNameHtml & "</a></td>" & chr(10))
				Response.Write("	<td width=''>" & summaryReportLink & "<img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'></a></td>" & chr(10))
				Response.Write("	<td align='left' class='fontSmall'>" & groupExpected & "</td>" & chr(10))
				Response.Write("	<td align='left' class='fontSmall'>" & groupActual & "</td>" & chr(10))
				Response.Write("	<td align='left' class='fontSmall'>" & activeGroupStatus & "</td>" & chr(10))
				Response.Write("  </tr>" & chr(10))
							
				rsDB.MoveNext
								
				if rowFormat = "tableFont" then
					rowFormat = "tableFont2"
					else
						rowFormat = "tableFont"
				end if
			wend
			
			rsDB.close
	
			else ' no groups found
				Response.Write("<tr><td colspan='1'><img src='../images/system/icon_ex.gif' width='18' height='18'></td><td colspan='" & colSpan-1 & "'>No stores are available.</td></tr>" & chr(10))
		end if
	end if ' session("memberID") > 0
	call hr()
	colSpan = oldColSpan
	set rsDB = Nothing
%>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/responsive/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>
