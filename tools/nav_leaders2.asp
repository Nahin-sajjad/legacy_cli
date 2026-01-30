<%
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
//	popup window opener 6/1/5
	var newPopupWindow
	function openPopupWindow(pageName,windowHeight,windowWidth) {
		
		if (!newPopupWindow || newPopupWindow.closed) {
			newPopupWindow=window.open( pageName ,'popup_window','scrollbars,resizable,status,height=' + windowHeight + ',width=' + windowWidth + ',screenX=260,screenY=160' );
			if (!newPopupWindow.opener) {
				newPopupWindow.opener = window;
				}
			} else {
				newPopupWindow.location.href = pageName;
				newPopupWindow.focus();
			}
		} // openPopupWindow
//-->
</script>

<style>
body{
background-color:#ddd;	
}
</style>

</head>

<body>

<div class="" style="margin-left:0px; width:100%; margin-top:10px;"><center>
<table align="center" border="0" cellpadding="0" cellspacing="0" width="100%">
  <tr>
	<td><a href="account.asp" target="main2" style="background-image:url(../images/icons/63272.png);" class="navI3">Resource Center Home</a></td>
  </tr>
  <tr>
	<td valign="middle" ><a href="../<%=application("cartFolder")%>/group_request.asp" target="main2" style="background-image:url(../images/icons/70526.png);" class="navI3">Request A New Group</a></td>
  </tr>  
<!--  <tr>
	<td><a href="group_menu.asp?gc=<%=session("memberGroupCode")%>" class="navI3" target="main2">Group <%=session("memberGroupCode")%> Details</a></td>
  </tr>-->
<%
'	Display groups down menu for leaders
'	if session("accountType") = 2 then Response.Write("<tr><td><span class='navI3'>" & session("groupMenuHtml") & "</span></td></tr>" & chr(10))
	
'  <tr>
'	<td><a href="group_export.asp" class="navI3" target="main2">Data Files and SPSS</a></td>
'  </tr>
%>
  <tr>
	<td valign="middle"><a href="groups.asp" target="main2" style="background-image:url(../images/icons/35920.png);" class="navI3">All My Groups</a></td>
  </tr>
  <tr>
	<td><a href="account_orders.asp" class="navI3" target="main2" style="background-image:url(../images/icons/61122.png);" class="navI3">Order History</a></td>
  </tr>
  <tr>
	<td><a href="../kb/pricing_schedule.asp" target="main2" style="background-image:url(../images/icons/67049.png);" class="navI3">Pricing Schedule</a></td>
  </tr>
<!--  <tr>
	<td><a href="group_tools.asp?task=autoEmails" target="main2" style="background-image:url(../images/icons/1915.png);" class="navI3">Send Emails and Notices</a></td>
  </tr> -->
<!--  <tr>
	<td><a href="documents_display.asp?docTypeID=11" target="main2" style="background-image:url(../images/icons/31866.png);" class="navI3">Newsletters</a></td>
  </tr>-->
  <!--  <tr>	<td><a href='documents_display.asp?docTypeID=4' class='navI3' target='main2'>Conventions and Codes</a></td>  </tr>-->
<!--  <tr>
	<td><a href="documents_display.asp?docTypeID=3" class="navI3" target="main2">Group Leader Documents</a></td>
  </tr> -->
<!--  <tr>
	<td><a href="documents_display.asp?docTypeID=6" class="navI3" target="main2">Instructions &amp; Useful Tools</a></td>
  </tr> -->
<!--  <tr>
	<td><a href="documents_display.asp?docTypeID=5" class="navI3" target="main2">Connective Leadership Articles</a></td>
  </tr> -->
  <tr>
	<td><a href="resources.asp" target="main2" style="background-image:url(../images/icons/7915.png);" class="navI3">Helpful Docs / Links</a></td>
  </tr>
  <tr>
<!--  <tr>
	<td><a href="javascript:openPopupWindow('contact.asp',400,700);" target="main2" style="background-image:url(../images/icons/12236.png);" class="navI3">Contact CLI</a></td>
  </tr>-->
  <tr>
<!--	<td><a href="../kb/codes_menu.asp" class="navI3" target="main2">Conventions and Codes</a></td>-->
  </tr>  
<!--  <tr>
	<td><a href="account_edit.asp" class="navI3" target="main2">Account Profile</a></td>
  </tr>  -->
<!--  <tr>
	<td><a href="../index.asp?task=logout" class="navI3" target="main2">CLI Home Page</a></td>
  </tr>-->
  <%
  if (session("seminarType")<> "") then
	dim seminarType
  	if (session("seminarType") = 1) then seminarType = "cts"
  	if (session("seminarType") = 2) then seminarType = "ats"
  	if (session("seminarType") = 3) then seminarType = "APU_Fall_2015"
  	if (session("seminarType") = 4) then seminarType = "CTS_2016_Jan"
  	if (session("seminarType") = 5) then seminarType = "ATS_2016_Jan"
  	if (session("seminarType") = 6) then seminarType = "APU_Spring_2016_CTS"
  	if (session("seminarType") = 7) then seminarType = "CTS_Aug_2016"
  	if (session("seminarType") = 8) then seminarType = "ATS_Aug_2016"
  %>
  <tr>
	<td><a href="/seminarworkbook/<% response.Write(seminarType)%>/application/index.php?lastName=<% response.Write( session("lastName") & "&firstName=" & session("firstName") )%>&seminarKey=<% response.Write( session("seminarFileAccess") ) %>" target="_blank" style="background-image:url(../images/icons/workbook.png);" class="navI3">Seminar Workbook</a></td>
  </tr>
  <%
  end if
  %>


</table>
</center></div>

</body>
</html>
