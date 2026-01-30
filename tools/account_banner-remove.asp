<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	session("memberAccess") = true
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if not session("memberAccess") and not session("passAccess") then Response.Redirect("account_login.asp?task=logout")

'	+++++	Define page vars
	frameName = "account"
	extraWidth = 10
	tableWidth = 680 - extraWidth
	colSpan = 2

	pageTitle = "CLI Certified Practitioners' Resource Center"
	
	msgCode = Request.QueryString("msgCode")
	dim msgText(13)
'	msgText(0) = "The shopping cart has been cleared <font color='#009900'>successfully</font>.<br>&nbsp;"
	msgText(1) = "Your contact information has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
	msgText(2) = "<font color='#990000'>There has been an error processing your order.</font><br>The order was not saved or received by " & Application("companyName") & ".  Please try again or " & application("webmasterLink") & " if the problem continues.</font><br>&nbsp;"
	msgText(3) = "That order could not be displayed<br>&nbsp;"
	msgText(4) = "The ID# for that order is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(5) = "The ID# for your account was not valid when updating your contact information.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(6) = "The Group Status Report has been emailed <br>&nbsp;<br>successfully.</big><br>&nbsp;" ' reports_group_summary.asp
	msgText(7) = "That document type is not available for viewing at this time.</big><br>&nbsp;" ' reports_group_summary.asp
'	msgText(8) = "The group code needed to close the group was not valid.</big><br><font color='#990000'>No actions were completed.</font><br>&nbsp;" ' group_close.asp
'	msgText(9) = "The group code needed to email information was not valid.</big><br><font color='#990000'>No actions were completed.</font><br>&nbsp;" ' group_close.asp
	msgText(10) = "The graph could not be generated. Error #" & Request.QueryString("eCode") & "<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(11) = "The graph could not be generated due to an issue with memberGroupCode.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(12) = "The ID# for that participant is not valid.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	msgText(13) = "The information for that participant could not be be found but the ID# is valid.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
	
'	if session("proForm") then professionalText = ",&nbsp;" & session("proOrg") & " professional."
'	add getProOrg() function ?
	cartText = "<img src='../images/nav_dot.gif'>&nbsp;There are no items in your shopping cart"
	if Session("cartItem") > 0 then cartText = "<img src='../images/nav_dot.gif'>&nbsp;" & formatS(Session("cartItem"),"item is","items are") & " currently in your shopping cart.  <a href='cart_display.asp' class='linkMed'>View your shopping cart</a>, or <a href='cart_order_review.asp' class='linkMed'>check out</a>"
	
	pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner_menu-remove.asp'-->

<div align='center'><center>
<table class='tableStyle1i' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='26'><%=pageTitle%></td>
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
<%
	call displayValidationMsg(msgCode,true) ' functions_extras.asp
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;Welcome back <%=session("memberName")%><%=professionalText%></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>
<%
'	if session("proForm") then
'		Response.Write("<img src='../images/nav_dot.gif'>&nbsp;Pro-form pricing for your account is <font color='#009900'><b>active</b></font>.")
'	end if
%>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>
<%
	if session("accountType") = 8 then ' group setup request applicant
		Response.Write("<img src='../images/nav_dot.gif'>&nbsp;Your status as a group leader is <font color='#990000'>under review</font>.<br>&nbsp;&nbsp;&nbsp;If you have recently applied to be a group leader your request may not have been processed yet.<br>&nbsp;&nbsp;&nbsp;Please allow 2-4 working days for us to verify your records.<br>&nbsp;&nbsp;&nbsp;An email will be sent to you when your account is ready.")
	end if
%>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="account_edit.asp?editOnly=true" class="linkMed">Update your contact information</a></td>
  </tr>
<%
	if session("accountType") = 1 or session("accountType") = 2 then ' display to customers and leaders
%>
	  <tr>
		<td colspan='<%=colSpan%>'><%=cartText%></td>
	  </tr>
<%
	end if
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="account_login.asp?task=logout" class="linkMed">Log out</a> when you are finished using this area.</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
<%
	if session("accountType") = 2 then ' display to leaders
%>
  <tr>
	<td colspan="<%=colSpan%>"><font class="fontLarge"><b>Open Groups</b></font></td>
  </tr>
<%	call hr() %>
  <tr>
	<td colspan="<%=colSpan%>">
	<table class='fontSmall' align='center' border='0' cellpadding='0' cellspacing='0' width='100%'>

 <%
	oldColSpan = colSpan
	colSpan = 6
	
  	if session("memberID") > 0 then ' list groups assigned to this account
		groupCount = 0
'		SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed, info.asiUsers, info.oasiUsers, info.assetUsers, info.asiCount, info.oasiCount, info.assetCount FROM info WHERE ID=" & session("memberID") & " AND dateClosed IS NULL ORDER BY  groupCode DESC, dateClosed ASC"
		SQL = "SELECT info.logID, info.activeRecord, info.groupCode, info.groupName, info.groupTypeID, info.dateClosed, infoInfo.asiUsers, infoInfo.oasiUsers, infoInfo.assetUsers, infoInfo.aspAsiUsers, infoInfo.aspOasiusers, infoInfo.asiCount, infoInfo.oasiCount, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetPosCount, infoInfo.aspAsiCount, infoInfo.aspOasiCount FROM info INNER JOIN infoInfo ON info.logID = infoInfo.logID WHERE info.ID=" & session("memberID") & " AND dateClosed IS NULL ORDER BY groupCode DESC, dateClosed ASC"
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
				if not(CBool(rsDB("activeRecord"))) then groupCodeHtml = "<strike>" & groupCode & "</strike>"
					
				groupName = rsDB("groupName")
				groupNameHtml = groupName
				if rsDB("groupTypeID") = 2 then ' 360 feedback group
					groupNameHtml = groupNameHtml & "&nbsp;<font color='#" & application("graphColor360") & "'>(360&deg; feedback group)</font>"
				end if
		
				if not(CBool(rsDB("activeRecord"))) then 
					groupNameHtml = "<strike>" & groupName & "</strike>"
				end if
					
				if not isNull(rsDB("dateClosed")) then
					groupCodeHtml = "<font color='#999999'>" & groupCodeHtml & "</font>"
					groupNameHtml = "<font color='#999999'>" & groupNameHtml & "</font>"
				end if
									
				groupDisplayLink = "<a href='group_menu.asp?gc=" & groupCode & "' class='linkSmall'>"
				summaryReportLink = "<a href='reports_group_summary.asp?gc=" & groupCode & "' class='linkSmall'>"
				
				asiUsers = rsDB("asiUsers") ' expected
				if not isNumeric(asiUsers) or asiUsers = "" then asiUsers = 0
				oasiUsers = rsDB("oasiUsers") ' expected
				if not isNumeric(oasiUsers) or oasiUsers = "" then oasiUsers = 0
				aspAsiUsers = rsDB("aspAsiUsers") ' expected
				if not isNumeric(aspAsiUsers) or aspAsiUsers = "" then aspAsiUsers = 0
				aspOasiUsers = rsDB("aspOasiUsers") ' expected
				if not isNumeric(aspOasiUsers) or aspOasiUsers = "" then aspOasiUsers = 0
				assetUsers = rsDB("assetUsers") ' expected
				if not isNumeric(assetUsers) or assetUsers = "" then assetUsers = 0
				
	'			+++++	Get 360 focal group record count info
				evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
	'			-1 = not a 360 group, 0 = valid 360 feedback group; no
				if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
				aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
	'			-1 = not a 360 group, 0 = valid 360 feedback group; no
				if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0
			
				totalCount = rsDB("asiCount") + rsDB("oasiCount") + rsDB("assetCount") + rsDB("assetTaskCount") + rsDB("assetPosCount") + evaluatorCount + rsDB("aspAsiCount") + rsDB("aspOasiCount") + aspEvalCount
				
				activeGroupStatus = " <font color='#009900'>Group Open</font>"' | <a href='group_close.asp?gc=" & groupCode & "' class='linkSmall'>Close group</a>"
				if not isNull(rsDB("dateClosed")) then activeGroupStatus = " <font color='#000000'>Group closed</font> " & rsDB("dateClosed")
				
				groupExpected = "Expected: " & (asiUsers + oasiUsers + assetUsers _ aspAsiUsers + aspOasiUsers)
				groupActual = "Actual: " & totalCount
				
				Response.Write("  <tr class='" & rowFormat & "'>" & chr(10))
	'			Response.Write("	<td valign='top' style='border: #999999; border-style: solid; border-top-width: 0px; border-right-width: 0px; border-bottom-width: 0px; border-left-width: 2px;'><img src='../images/nav_dot_td.gif' width='12' height='18'>&nbsp;</td>" & chr(10))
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
				Response.Write("<tr><td colspan='1'><img src='../images/system/icon_ex.gif' width='18' height='18'></td><td colspan='" & colSpan-1 & "'>No groups are currently open.</td></tr>" & chr(10))
		end if
	end if ' session("memberID") > 0
	call hr()
	colSpan = oldColSpan
%>
	</table>
	</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
<%
	end if
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>"><font class="fontLarge"><b>Resources</b></font></td>
  </tr>
<%	call hr() %>
  <tr>
	<td colspan='<%=colSpan%>'>The <%=application("companyName")%> has created a library of documents designed to help you learn more about Connective Leadership and use Achieving Styles more effectively.</td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="documents_display.asp?docTypeID=5" class="linkMed">Articles</a> about Connective Leadership and Achieving Styles</td>
  </tr><!--
  <tr>
	<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="documents_display.asp?docTypeID=4" class="linkMed">Conventions and Codes</a> used by the Achieving Styles Institute</td>
  </tr>-->
<%
'	if session("accountType") = 2 or session("accountType") = 8 then ' Certified Practitioners or leader requests
	if session("accountType") = 2 then ' Certified Practitioners
%>
		<tr>
			<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="documents_display.asp?docTypeID=6" class="linkMed">Instructions & Help</a> about using the Achieving Styles systems, instruments and tools</td>
		</tr>
		<tr>
			<td colspan='<%=colSpan%>'><img src="../images/nav_dot.gif" width="10" height="18">&nbsp;<a href="documents_display.asp?docTypeID=3" class="linkMed">Group Leader</a> specific documents</td>
		</tr>
<%
	end if
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  	<!--begin inner frame close-->
	</table>
	</td>
  </tr><!--end inner frame close-->
</table>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>
