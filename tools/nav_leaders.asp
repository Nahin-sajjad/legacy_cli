<%
Response.Redirect "nav_leaders2.asp"
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	session("memberAccess") = true
	
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<%
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
'	if not session("memberAccess") or session("accountType") <> 2 then Response.Redirect("account_login.asp?task=logout")
	if not session("passAccess") then
		if not session("memberAccess") and not session("passAccess") then response.Redirect("account_login.asp?task=logout")
		if session("memberAccess") and session("accountType") <> 2 then response.Redirect("account_login.asp?task=logout")
	end if
	
'	+++++	Define page vars
	frameName = "nav_leaders"
	tableWidth = 260
	colSpan = 2
		
	pageTitle = "Welcome " & session("memberName")
	
	pageIconHtml = "<img src='../images/system/icon_system_intranet.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">
<script src="//ajax.googleapis.com/ajax/libs/jquery/1.11.2/jquery.min.js"></script>
<script language="JavaScript">
<!--

	function validateOverlay() {
		var form = document.overlayRecords;
		if ( form.overlayRecord1.value.length == 0 || form.overlayRecord2.value.length == 0 ) {
//			var otxt = "Overlay graphs are created by drawing polar graphs for two different records on the same page. Any combination of records is allowed and individual (13R), organizational (13O), "
//			otxt += "group composite (13G, 13M, 13F, 13GO, 13MO, 13FO), database composite (13C), and ASSET (13A) record types can be used. Press Cancel to enter ASI ID numbers into both boxes and try "
//			otxt += "again or click OK to view more detailed instructions on creating overlay graphs."
//			if ( confirm(otxt) ) { parent.main2.location.href='../kb/menu_inventory.asp#overlayInfo'; }
			var otxt = "Overlay graphs are created by drawing polar graphs for two different records on the same page. Any combination of records is allowed and individual (13R), organizational (13O), "
			otxt += "group composite (13G, 13M, 13F, 13GO, 13MO, 13FO), database composite (13C), and ASSET (13A) record types can be used. Press OK to enter ASI ID numbers into both boxes and try "
			otxt += "again."
			alert(otxt);
			if ( form.overlayRecord2.value.length == 0 ) { form.overlayRecord2.focus(); }
			if ( form.overlayRecord1.value.length == 0 ) { form.overlayRecord1.focus(); }
			return;
		} else {
			form.submit();
		}
	} // validateOverlay()
			
//-->
</script>
<style>
	.inputField1 { background-color: #eeeeee; font-family: arial, helvetica; font-size: 11px; width: 50px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.inputField2 { text-align:center; background-color: #eeeeee; font-family: arial, helvetica; width: 80px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.selectField { background-color: #eeeeee; font-family: arial, helvetica; font-size: 11px; width: 240px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body>

<div class="divStyle1" style="margin-left:20px; width:270px; margin-top:10px;"><center>
<table align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td><a href="account.asp" class="navI" target="main2">Resource Center Home</a></td>
  </tr>
  <tr>
	<td><a href="../<%=application("cartFolder")%>/group_request.asp" class="navI" target="main2">Request A New Group</a></td>
  </tr>  
<!--  <tr>
	<td><a href="group_menu.asp?gc=<%=session("memberGroupCode")%>" class="navI" target="main2">Group <%=session("memberGroupCode")%> Details</a></td>
  </tr>-->
<%
'	Display groups down menu for leaders
'	if session("accountType") = 2 then Response.Write("<tr><td><span class='navI'>" & session("groupMenuHtml") & "</span></td></tr>" & chr(10))
	
'  <tr>
'	<td><a href="group_export.asp" class="navI" target="main2">Data Files and SPSS</a></td>
'  </tr>
%>
  <tr>
	<td><a href="groups.asp" class="navI" target="main2">All My Groups</a></td>
  </tr>
  <tr>
	<td><a href="account_orders.asp" class="navI" target="main2">Order History</a></td>
  </tr>
  <tr>
	<td><a href="../kb/pricing_schedule.asp" class="navI" target="main2">Pricing Schedule</a></td>
  </tr>
  <tr>
	<td><a href="group_tools.asp?task=autoEmails" class="navI" target="main2">Send Emails and Notices</a></td>
  </tr>
  <tr>
	<td><a href="documents_display.asp?docTypeID=11" class="navI" target="main2">Newsletters</a></td>
  </tr>
  <!--  <tr>	<td><a href='documents_display.asp?docTypeID=4' class='navI' target='main2'>Conventions and Codes</a></td>  </tr>-->
<!--  <tr>
	<td><a href="documents_display.asp?docTypeID=3" class="navI" target="main2">Group Leader Documents</a></td>
  </tr> -->
<!--  <tr>
	<td><a href="documents_display.asp?docTypeID=6" class="navI" target="main2">Instructions &amp; Useful Tools</a></td>
  </tr> -->
<!--  <tr>
	<td><a href="documents_display.asp?docTypeID=5" class="navI" target="main2">Connective Leadership Articles</a></td>
  </tr> -->
  <tr>
	<td><a href="resources.asp" class="navI" target="main2">Helpful Docs / Downloads / Links</a></td>
  </tr>
  <tr>
<!--	<td><a href="../kb/codes_menu.asp" class="navI" target="main2">Conventions and Codes</a></td>-->
  </tr>  
<!--  <tr>
	<td><a href="account_edit.asp" class="navI" target="main2">Account Profile</a></td>
  </tr>  -->
<!--  <tr>
	<td><a href="../index.asp?task=logout" class="navI" target="main2">CLI Home Page</a></td>
  </tr>-->

<form method="post" action="../tools/graph_setup_overlay.asp?navForm=yes" target="main2" id="overlayRecords" name="overlayRecords">
  <tr>
	<td>&nbsp;<a href="../kb/menu_graphs_cp.asp" class="navI2" target="main2">Overlay Graphs</a><br />
		&nbsp;<span class='navI2'><input class='inputField2' type="text" name="overlayRecord1" value='<%=session("overlayRecord1")%>' size="4" onBlur="this.value=jQuery.trim(this.value)">
		&amp;&nbsp;<input class='inputField2' type="text" name="overlayRecord2" value='<%=session("overlayRecord2")%>' size="4" onBlur="this.value=jQuery.trim(this.value)"></span>
		&nbsp;<a href="javascript:validateOverlay();" class="navI2" onMouseOver="overlayGraph.src='images/icon_overlay_graph_hover.gif'" onMouseOut="overlayGraph.src='images/icon_overlay_graph.gif'">
		<img name='overlayGraph' src='images/icon_overlay_graph.gif' width='34' height='18' border='0' valign="middle"><br /><br />
		</a>
	</td>
  </tr>
</form>
  <%
  if (session("seminarType")<> "") then
	dim seminarType
  	if (session("seminarType") = 1) then seminarType = "cts"
  	if (session("seminarType") = 2) then seminarType = "ats"
  	if (session("seminarType") = 3) then seminarType = "APU_Fall_2015"
  	if (session("seminarType") = 4) then seminarType = "CTS_2016_Jan"
  	if (session("seminarType") = 5) then seminarType = "ATS_2016_Jan"
  %>
  <tr>
	<td><a href="/seminarworkbook/<% response.Write(seminarType)%>/application/index.php?lastName=<% response.Write( session("lastName") & "&firstName=" & session("firstName") )%>&seminarKey=<% response.Write( session("seminarFileAccess") ) %>" target="_blank" class="navI" style="border-top:1px solid #ccc;">Seminar Workbook</a></td>
  </tr>
  <%
  end if
  %>

</table>
</center></div>

</body>
</html>
