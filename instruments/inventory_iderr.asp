<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	version 8.0 5/14/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
	Response.Buffer = true

	menuName = "inv"

%>

<!--#include virtual='/ssi/functions_record_display.asp'--><!-- getGroupLeaderName() &	getGroupLeaderEmail() -->
<!--#include virtual="/ssi/reset_sessions.asp"-->
<!--#include virtual='/ssi/dbconn.asp'-->

<%
'	+++++	Define page vars
	tableWidth = 670
	colSpan = 4
	
	pageTitle = "Inventory ID Error"
	accountFound = true ' allows initial text message on login page
	
%>		<!--#include virtual="/ssi/reset_sessions.asp"--> <%
	session.Timeout = 20 ' reset to default
	session("asiAllowed") = false
	session("oasiAllowed") = false
	session("assetAllowed") = false
	session("assetTaskAllowed") = false
	session("assetPosAllowed") = false
	session("aspAsiAllowed") = false
	session("aspOasiAllowed") = false
	session("resultsAccess") = false
	session("asiID") = 0
	session("invLastName") = ""
	p_uid=""
	session("groupCode") = ""
	session("lblVersion") = ""
	session("invUserName")=""
	session("invPassword")=""
	session("invEmail") = ""
	'Response.Redirect("info.asp")
	'Response.Redirect("login_inventory.asp")

	showLanguages = true ' for ssi/banner.asp
	imgOpen = "<img src='images/" & session("language") ' create folder path name
	imgClose = ".gif' border='0'>"
	
	dim login()
	textCount=2
	redim login(textCount)
'	login(1) = "An ID Error has occurred during the inventory."
	login(1) = "A Session Error has occurred during the inventory."
	login(1) = login(1) & "<br />You will need to log back into the inventory and you will be able to"
	login(1) = login(1) & "<br />resume where you left off after entering your initial information."
	login(2) = "Click HERE To Log Back In"

	imageText = "<img src='../images/logo_inventories.gif' border='0' width='100' height='100'>"
%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="JavaScript">
<!--
    if (top != self){ top.location.href = "inventory_iderr.asp"; } // check for frames
// -->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 13px; height: 20px; width: 180px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background="../images/background.gif">

<!--#include virtual='/ssi/banner.asp'-->

<div align="center"><center>
<table class='tableStyle2m' border="0" cellpadding="0" cellspacing="0" width="680">
  <tr>
    <td><img src="../images/spacer.gif" height="1" width="110"></td>
    <td><img src="../images/spacer.gif" height="1" width="190"></td>
    <td><img src="../images/spacer.gif" height="1" width="190"></td>
    <td><img src="../images/spacer.gif" height="1" width="110"></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr>
	<td rowspan="3" valign="top"><%=imageText%></td>
	<td colspan="<%=colSpan-1%>" align="center" class="fontLarge">
		<font color='#990000'><%=login(1)%></font>
	</td>
	<td rowspan="3"></td>
  </tr>
 </table>
 <p><a href="login_inventory.asp" style="text-decoration:none;"><%=login(2)%></a></p>
</center></div>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='10' height='400'>
</body>
</html>